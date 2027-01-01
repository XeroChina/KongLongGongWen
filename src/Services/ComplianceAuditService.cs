using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Models;

namespace 公文排版.Services
{
    /// <summary>体检问题严重级别。</summary>
    public enum AuditSeverity
    {
        /// <summary>严重违规</summary>
        Error = 0,
        /// <summary>建议优化</summary>
        Warning = 1
    }

    /// <summary>体检规则代码（8 类高频问题）。</summary>
    public enum AuditRuleCode
    {
        MissingFont = 0,
        FullWidthLevel3Dot = 1,
        WrongYearBracket = 2,
        LeadingZeroDate = 3,
        HeadingTrailingPeriod = 4,
        HeadingNumberingIssue = 5,
        OrphanHeading = 6,
        HiddenTextResidual = 7
    }

    /// <summary>单条体检问题。</summary>
    public class AuditIssue
    {
        /// <summary>规则代码</summary>
        public AuditRuleCode RuleCode { get; set; }
        /// <summary>严重级别</summary>
        public AuditSeverity Severity { get; set; }
        /// <summary>问题标题</summary>
        public string Title { get; set; }
        /// <summary>问题描述</summary>
        public string Description { get; set; }
        /// <summary>文档段落号（1 基），0 表示文档级问题</summary>
        public int ParagraphIndex { get; set; }
        /// <summary>原文片段</summary>
        public string Snippet { get; set; }
        /// <summary>是否支持一键修复</summary>
        public bool CanAutoFix { get; set; }

        /// <summary>严重级别显示文本。</summary>
        public string SeverityText
        {
            get { return Severity == AuditSeverity.Error ? "严重" : "建议"; }
        }
    }

    /// <summary>
    /// Task C4：公文国标合规体检（离线）。文本规则为纯 C# 可测核心，
    /// 另含 Word 专属规则（缺失字体、孤行标题、残留隐藏文字）。
    /// </summary>
    public static class ComplianceAuditService
    {
        private static readonly Regex Level1Regex = new Regex(
            @"^([一二三四五六七八九十]{1,3})\s*、", RegexOptions.Compiled);
        private static readonly Regex Level2Regex = new Regex(
            @"^[（(]\s*([一二三四五六七八九十]{1,3})\s*[）)]", RegexOptions.Compiled);
        private static readonly Regex Level3Regex = new Regex(
            @"^(\d{1,2})\s*([.．、])", RegexOptions.Compiled);
        private static readonly Regex Level4Regex = new Regex(
            @"^[（(]\s*(\d{1,2})\s*[）)]", RegexOptions.Compiled);

        // 年份错括号：中文六角括号以外的 [2026] 【2026】 (2026) （2026）
        private static readonly Regex YearBracketRegex = new Regex(
            @"[\[\(（【]\s*(\d{4})\s*[\]\)）】]", RegexOptions.Compiled);

        // 日期前导零：2026年05月 / 05日
        private static readonly Regex DateLineRegex = new Regex(
            @"\d{4}\s*年\s*(0\d|\d{1,2})\s*月\s*(0\d|\d{1,2})\s*日", RegexOptions.Compiled);

        private const int MaxAuditParagraphs = 2000;
        private const int MaxSnippetLength = 34;

        /// <summary>
        /// 纯文本体检核心：仅检查第 2~6 类文本规则，便于离线自动化验证。
        /// </summary>
        public static List<AuditIssue> AuditTextLines(IList<string> lines)
        {
            List<AuditIssue> issues = new List<AuditIssue>();
            if (lines == null || lines.Count == 0) return issues;

            int expectedLevel1 = 1;
            int expectedLevel2 = 1;
            int lastHeadingLevel = 0;

            for (int i = 0; i < lines.Count; i++)
            {
                string raw = lines[i] ?? string.Empty;
                string text = raw.Trim();
                if (text.Length == 0) continue;
                int paragraphIndex = i + 1;

                CheckYearBracket(issues, text, paragraphIndex);
                CheckLeadingZeroDate(issues, text, paragraphIndex);

                Match level3 = Level3Regex.Match(text);
                if (level3.Success && level3.Groups[2].Value != ".")
                {
                    issues.Add(new AuditIssue
                    {
                        RuleCode = AuditRuleCode.FullWidthLevel3Dot,
                        Severity = AuditSeverity.Warning,
                        Title = "三级标题序号分隔符不规范",
                        Description = "三级标题应使用半角句点（1.），当前使用了「" + level3.Groups[2].Value + "」。",
                        ParagraphIndex = paragraphIndex,
                        Snippet = BuildSnippet(text),
                        CanAutoFix = true
                    });
                }

                int headingLevel = DetectHeadingLevel(text, level3.Success);
                if (headingLevel > 0)
                {
                    if (text.EndsWith("。", StringComparison.Ordinal) && text.Length <= 40
                        && TitleNumberingHelper.FindInlineHeadingLength(text) < 0
                        && text.IndexOf('。') == text.Length - 1)
                    {
                        issues.Add(new AuditIssue
                        {
                            RuleCode = AuditRuleCode.HeadingTrailingPeriod,
                            Severity = AuditSeverity.Warning,
                            Title = "独立标题末尾误加句号",
                            Description = "独立标题（第 " + headingLevel + " 级）末尾不应加句号。",
                            ParagraphIndex = paragraphIndex,
                            Snippet = BuildSnippet(text),
                            CanAutoFix = true
                        });
                    }

                    if (lastHeadingLevel > 0 && headingLevel > lastHeadingLevel + 1)
                    {
                        issues.Add(new AuditIssue
                        {
                            RuleCode = AuditRuleCode.HeadingNumberingIssue,
                            Severity = AuditSeverity.Warning,
                            Title = "标题层级跳级",
                            Description = "标题从第 " + lastHeadingLevel + " 级直接跳到第 " + headingLevel + " 级。",
                            ParagraphIndex = paragraphIndex,
                            Snippet = BuildSnippet(text),
                            CanAutoFix = false
                        });
                    }
                    lastHeadingLevel = headingLevel;
                }

                if (Level1Regex.IsMatch(text))
                {
                    expectedLevel2 = 1;
                    int number = ChineseToInt(Level1Regex.Match(text).Groups[1].Value);
                    if (number > 0 && number != expectedLevel1)
                    {
                        issues.Add(new AuditIssue
                        {
                            RuleCode = AuditRuleCode.HeadingNumberingIssue,
                            Severity = AuditSeverity.Warning,
                            Title = "一级标题序号跳号或重号",
                            Description = "一级标题序号应为「" + IntToChinese(expectedLevel1) + "、」，当前为「" + IntToChinese(number) + "、」。",
                            ParagraphIndex = paragraphIndex,
                            Snippet = BuildSnippet(text),
                            CanAutoFix = false
                        });
                        expectedLevel1 = number;
                    }
                    expectedLevel1++;
                }
                else if (Level2Regex.IsMatch(text))
                {
                    int number = ChineseToInt(Level2Regex.Match(text).Groups[1].Value);
                    if (number > 0 && number != expectedLevel2)
                    {
                        issues.Add(new AuditIssue
                        {
                            RuleCode = AuditRuleCode.HeadingNumberingIssue,
                            Severity = AuditSeverity.Warning,
                            Title = "二级标题序号跳号或重号",
                            Description = "二级标题序号应为「（" + IntToChinese(expectedLevel2) + "）」，当前为「（" + IntToChinese(number) + "）。",
                            ParagraphIndex = paragraphIndex,
                            Snippet = BuildSnippet(text),
                            CanAutoFix = false
                        });
                        expectedLevel2 = number;
                    }
                    expectedLevel2++;
                }
            }

            return issues;
        }

        private static void CheckYearBracket(List<AuditIssue> issues, string text, int paragraphIndex)
        {
            MatchCollection matches = YearBracketRegex.Matches(text);
            foreach (Match m in matches)
            {
                string open = m.Value.Substring(0, 1);
                string close = m.Value.Substring(m.Value.Length - 1, 1);
                if (open == "〔" && close == "〕") continue;
                if (open == "（" && close == "）") continue;
                if (open == "(" && close == ")") continue;

                issues.Add(new AuditIssue
                {
                    RuleCode = AuditRuleCode.WrongYearBracket,
                    Severity = AuditSeverity.Error,
                    Title = "年份括号不规范",
                    Description = "发文字号年份应使用六角括号「〔" + m.Groups[1].Value + "〕」，当前为「" + m.Value + "」。",
                    ParagraphIndex = paragraphIndex,
                    Snippet = BuildSnippet(text),
                    CanAutoFix = true
                });
            }
        }

        private static void CheckLeadingZeroDate(List<AuditIssue> issues, string text, int paragraphIndex)
        {
            Match m = DateLineRegex.Match(text);
            if (!m.Success) return;

            string month = m.Groups[1].Value;
            string day = m.Groups[2].Value;
            if (!month.StartsWith("0", StringComparison.Ordinal) && !day.StartsWith("0", StringComparison.Ordinal))
            {
                return;
            }

            string monthText = month.StartsWith("0", StringComparison.Ordinal) ? month.Substring(1) : month;
            string dayText = day.StartsWith("0", StringComparison.Ordinal) ? day.Substring(1) : day;
            string suggestion = m.Value.Substring(0, m.Value.IndexOf('年')) + "年" + monthText + "月" + dayText + "日";

            issues.Add(new AuditIssue
            {
                RuleCode = AuditRuleCode.LeadingZeroDate,
                Severity = AuditSeverity.Warning,
                Title = "成文日期含前导零",
                Description = "成文日期的月、日不应补前导零，建议写作「" + suggestion + "」。",
                ParagraphIndex = paragraphIndex,
                Snippet = BuildSnippet(text),
                CanAutoFix = true
            });
        }

        private static int DetectHeadingLevel(string text, bool level3Matched)
        {
            if (Level1Regex.IsMatch(text)) return 1;
            if (Level2Regex.IsMatch(text)) return 2;
            if (level3Matched) return 3;
            if (Level4Regex.IsMatch(text)) return 4;
            return 0;
        }

        private static string BuildSnippet(string text)
        {
            if (text == null) return string.Empty;
            string cleaned = text.Replace("\r", " ").Replace("\n", " ").Trim();
            if (cleaned.Length <= MaxSnippetLength) return cleaned;
            return cleaned.Substring(0, MaxSnippetLength) + "…";
        }

        private static string CleanParaText(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            return text.Replace("\r", string.Empty).Replace("\a", string.Empty)
                .Replace("\v", string.Empty).Trim();
        }

        private static int DigitValue(char c)
        {
            switch (c)
            {
                case '一': return 1;
                case '二': return 2;
                case '三': return 3;
                case '四': return 4;
                case '五': return 5;
                case '六': return 6;
                case '七': return 7;
                case '八': return 8;
                case '九': return 9;
                default: return 0;
            }
        }

        private static int ChineseToInt(string text)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            int index = text.IndexOf('十');
            if (index < 0) return text.Length == 1 ? DigitValue(text[0]) : 0;

            int tens = index == 0 ? 1 : DigitValue(text[0]);
            int ones = index == text.Length - 1 ? 0 : DigitValue(text[text.Length - 1]);
            if (tens == 0) return 0;
            return tens * 10 + ones;
        }

        private static string IntToChinese(int number)
        {
            if (number <= 0) return string.Empty;
            if (number < 10) return DigitToChinese(number);
            if (number == 10) return "十";
            if (number < 20) return "十" + DigitToChinese(number - 10);
            int tens = number / 10;
            int ones = number % 10;
            return DigitToChinese(tens) + "十" + (ones > 0 ? DigitToChinese(ones) : string.Empty);
        }

        private static string DigitToChinese(int digit)
        {
            switch (digit)
            {
                case 1: return "一";
                case 2: return "二";
                case 3: return "三";
                case 4: return "四";
                case 5: return "五";
                case 6: return "六";
                case 7: return "七";
                case 8: return "八";
                case 9: return "九";
                default: return "〇";
            }
        }

        /// <summary>Word 全量体检：文本规则 + Word 专属规则。</summary>
        public static List<AuditIssue> AuditDocument(MSWord.Application app)
        {
            List<AuditIssue> issues = new List<AuditIssue>();
            if (app == null || app.Documents.Count == 0) return issues;

            MSWord.Document doc = app.ActiveDocument;

            List<string> lines = new List<string>();
            int paragraphCount = 0;
            try { paragraphCount = doc.Paragraphs.Count; }
            catch (Exception ex) { Debug.WriteLine("ComplianceAuditService.AuditDocument count: " + ex.Message); }

            int limit = Math.Min(paragraphCount, MaxAuditParagraphs);
            for (int i = 1; i <= limit; i++)
            {
                string text = string.Empty;
                try { text = CleanParaText(doc.Paragraphs[i].Range.Text); }
                catch (Exception ex) { Debug.WriteLine("ComplianceAuditService paragraph " + i + ": " + ex.Message); }
                lines.Add(text);
            }
            issues.AddRange(AuditTextLines(lines));

            issues.AddRange(AuditMissingFonts());
            issues.AddRange(AuditHiddenText(doc));
            issues.AddRange(AuditOrphanHeadings(doc));

            issues.Sort(delegate(AuditIssue a, AuditIssue b)
            {
                int sev = a.Severity.CompareTo(b.Severity);
                if (sev != 0) return sev;
                return a.ParagraphIndex.CompareTo(b.ParagraphIndex);
            });
            return issues;
        }

        private static List<AuditIssue> AuditMissingFonts()
        {
            List<AuditIssue> issues = new List<AuditIssue>();
            try
            {
                FormatPreset preset = PresetService.Current.GetActivePreset();
                List<MissingFontInfo> missing = FontAuditService.CheckPresetFonts(preset);
                for (int i = 0; i < missing.Count; i++)
                {
                    MissingFontInfo item = missing[i];
                    issues.Add(new AuditIssue
                    {
                        RuleCode = AuditRuleCode.MissingFont,
                        Severity = AuditSeverity.Error,
                        Title = "本机缺少公文字体",
                        Description = item.ElementName + " 需要「" + item.ExpectedFont + "」，建议替代：" + item.SuggestedFallback + "。",
                        ParagraphIndex = 0,
                        Snippet = item.ExpectedFont,
                        CanAutoFix = false
                    });
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ComplianceAuditService.AuditMissingFonts: " + ex.Message);
            }
            return issues;
        }

        private static List<AuditIssue> AuditHiddenText(MSWord.Document doc)
        {
            List<AuditIssue> issues = new List<AuditIssue>();
            try
            {
                MSWord.Range findRange = doc.Content;
                findRange.Find.ClearFormatting();
                findRange.Find.Font.Hidden = 1;
                int guard = 0;
                while (findRange.Find.Execute(string.Empty, false, false, false, false, false, true,
                           MSWord.WdFindWrap.wdFindStop, false, string.Empty, MSWord.WdReplace.wdReplaceNone))
                {
                    guard++;
                    int index = 0;
                    try
                    {
                        index = doc.Range(0, findRange.Start).Paragraphs.Count;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("ComplianceAuditService.HiddenText index: " + ex.Message);
                    }

                    string snippet = string.Empty;
                    try { snippet = BuildSnippet(CleanParaText(findRange.Text)); }
                    catch (Exception ex) { Debug.WriteLine("ComplianceAuditService.HiddenText snippet: " + ex.Message); }

                    issues.Add(new AuditIssue
                    {
                        RuleCode = AuditRuleCode.HiddenTextResidual,
                        Severity = AuditSeverity.Error,
                        Title = "残留隐藏文字",
                        Description = "文档中残留隐藏文字，定稿前应清除以免泄密或排版错乱。",
                        ParagraphIndex = index,
                        Snippet = snippet.Length > 0 ? snippet : "(隐藏内容)",
                        CanAutoFix = true
                    });

                    findRange.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);
                    if (guard > 200) break;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ComplianceAuditService.AuditHiddenText: " + ex.Message);
            }
            return issues;
        }

        private static List<AuditIssue> AuditOrphanHeadings(MSWord.Document doc)
        {
            List<AuditIssue> issues = new List<AuditIssue>();
            int paragraphCount = 0;
            try { paragraphCount = doc.Paragraphs.Count; }
            catch (Exception ex) { Debug.WriteLine("ComplianceAuditService.AuditOrphanHeadings count: " + ex.Message); }

            int limit = Math.Min(paragraphCount, MaxAuditParagraphs);
            for (int i = 1; i <= limit; i++)
            {
                MSWord.Paragraph paragraph = null;
                try { paragraph = doc.Paragraphs[i]; }
                catch (Exception ex) { Debug.WriteLine("ComplianceAuditService.orphan para: " + ex.Message); continue; }

                MSWord.Range range = paragraph.Range;
                int outlineLevel = 0;
                try { outlineLevel = Convert.ToInt32(range.ParagraphFormat.OutlineLevel); }
                catch (Exception ex) { Debug.WriteLine("ComplianceAuditService outline: " + ex.Message); }
                if (outlineLevel < 1 || outlineLevel > 4) continue;

                int keepWithNext = 0;
                try { keepWithNext = Convert.ToInt32(range.ParagraphFormat.KeepWithNext); }
                catch (Exception ex) { Debug.WriteLine("ComplianceAuditService keepwithnext: " + ex.Message); }
                if (keepWithNext != 0) continue;

                if (!IsHeadingNearPageBottom(range)) continue;

                string snippet = BuildSnippet(CleanParaText(range.Text));
                issues.Add(new AuditIssue
                {
                    RuleCode = AuditRuleCode.OrphanHeading,
                    Severity = AuditSeverity.Error,
                    Title = "标题未设段末防孤行",
                    Description = "该标题未设置 KeepWithNext 且紧邻页尾，可能被孤立在页末。",
                    ParagraphIndex = i,
                    Snippet = snippet.Length > 0 ? snippet : "(第 " + outlineLevel + " 级标题)",
                    CanAutoFix = true
                });
            }
            return issues;
        }

        private static bool IsHeadingNearPageBottom(MSWord.Range range)
        {
            try
            {
                MSWord.PageSetup pageSetup = range.Sections[1].PageSetup;
                float pos = Convert.ToSingle(range.Information[MSWord.WdInformation.wdVerticalPositionRelativeToPage]);
                float bottomLimit = pageSetup.PageHeight - pageSetup.BottomMargin;
                float remainingLines = (bottomLimit - pos) / 28f;
                return remainingLines < 5f;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ComplianceAuditService.IsHeadingNearPageBottom: " + ex.Message);
                return false;
            }
        }

        /// <summary>点击定位：选中问题段落并滚动到可视区域（段号 0 表示文档级问题，仅回到文首）。</summary>
        public static void NavigateToIssue(MSWord.Application app, AuditIssue issue)
        {
            if (app == null || app.Documents.Count == 0 || issue == null) return;

            try
            {
                MSWord.Document doc = app.ActiveDocument;
                MSWord.Range target;
                if (issue.ParagraphIndex > 0 && issue.ParagraphIndex <= doc.Paragraphs.Count)
                {
                    target = doc.Paragraphs[issue.ParagraphIndex].Range.Duplicate;
                }
                else
                {
                    target = doc.Content;
                    target.Collapse(MSWord.WdCollapseDirection.wdCollapseStart);
                }
                target.Select();
                try { app.ActiveWindow.ScrollIntoView(target, true); }
                catch (Exception ex) { Debug.WriteLine("ComplianceAuditService.ScrollIntoView: " + ex.Message); }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ComplianceAuditService.NavigateToIssue: " + ex.Message);
            }
        }

        /// <summary>修复单个问题（自带事务，可一步撤销）。</summary>
        public static bool FixIssue(MSWord.Application app, AuditIssue issue)
        {
            if (app == null || issue == null || !issue.CanAutoFix) return false;

            bool fixedOk = false;
            WordTransaction.Run(app, "修复体检问题：" + issue.Title, delegate
            {
                fixedOk = FixIssueCore(app, issue);
            });
            return fixedOk;
        }

        /// <summary>一键修复全部可修项（单次事务，一步撤销）。</summary>
        public static int FixAllAutoFixable(MSWord.Application app, IList<AuditIssue> issues)
        {
            if (app == null || issues == null || issues.Count == 0) return 0;

            List<AuditIssue> targets = new List<AuditIssue>();
            for (int i = 0; i < issues.Count; i++)
            {
                AuditIssue issue = issues[i];
                if (issue != null && issue.CanAutoFix) targets.Add(issue);
            }
            if (targets.Count == 0) return 0;

            int fixedCount = 0;
            WordTransaction.Run(app, "一键修复体检问题", delegate
            {
                for (int i = 0; i < targets.Count; i++)
                {
                    try
                    {
                        if (FixIssueCore(app, targets[i])) fixedCount++;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("ComplianceAuditService.FixAllAutoFixable item: " + ex.Message);
                    }
                }
            });
            return fixedCount;
        }

        private static bool FixIssueCore(MSWord.Application app, AuditIssue issue)
        {
            if (app == null || app.Documents.Count == 0 || issue == null) return false;

            MSWord.Document doc = app.ActiveDocument;
            switch (issue.RuleCode)
            {
                case AuditRuleCode.HiddenTextResidual:
                    return DeleteAllHiddenText(doc) >= 0;

                case AuditRuleCode.MissingFont:
                    return false;

                default:
                    if (issue.ParagraphIndex <= 0 || issue.ParagraphIndex > doc.Paragraphs.Count) return false;
                    MSWord.Range range = doc.Paragraphs[issue.ParagraphIndex].Range.Duplicate;
                    switch (issue.RuleCode)
                    {
                        case AuditRuleCode.FullWidthLevel3Dot:
                            return FixFullWidthLevel3Dot(range, doc);
                        case AuditRuleCode.WrongYearBracket:
                            return FixWrongYearBracket(range, doc);
                        case AuditRuleCode.LeadingZeroDate:
                            return FixLeadingZeroDate(range, doc);
                        case AuditRuleCode.HeadingTrailingPeriod:
                            return FixHeadingTrailingPeriod(range);
                        case AuditRuleCode.OrphanHeading:
                            return FixOrphanHeading(range);
                        default:
                            return false;
                    }
            }
        }

        private static bool FixFullWidthLevel3Dot(MSWord.Range range, MSWord.Document doc)
        {
            string text = range.Text;
            Match match = Level3Regex.Match(text);
            if (!match.Success) return false;
            if (match.Groups[2].Value == ".") return false;

            int offset = match.Index + match.Length - 1;
            MSWord.Range charRange = doc.Range(range.Start + offset, range.Start + offset + 1);
            charRange.Text = ".";
            return true;
        }

        private static bool FixWrongYearBracket(MSWord.Range range, MSWord.Document doc)
        {
            string text = range.Text;
            MatchCollection matches = YearBracketRegex.Matches(text);
            if (matches.Count == 0) return false;

            bool changed = false;
            for (int i = matches.Count - 1; i >= 0; i--)
            {
                Match m = matches[i];
                string open = m.Value.Substring(0, 1);
                string close = m.Value.Substring(m.Value.Length - 1, 1);
                if ((open == "〔" && close == "〕") || (open == "（" && close == "）") || (open == "(" && close == ")"))
                {
                    continue;
                }

                int openIndex = m.Index;
                int closeIndex = m.Index + m.Length - 1;
                MSWord.Range closeRange = doc.Range(range.Start + closeIndex, range.Start + closeIndex + 1);
                closeRange.Text = "〕";
                MSWord.Range openRange = doc.Range(range.Start + openIndex, range.Start + openIndex + 1);
                openRange.Text = "〔";
                changed = true;
            }
            return changed;
        }

        private static bool FixLeadingZeroDate(MSWord.Range range, MSWord.Document doc)
        {
            string text = range.Text;
            Match match = DateLineRegex.Match(text);
            if (!match.Success) return false;

            int removeCount = 0;
            for (int g = 2; g >= 1; g--)
            {
                Group group = match.Groups[g];
                if (!group.Success || !group.Value.StartsWith("0", StringComparison.Ordinal)) continue;
                int index = group.Index;
                MSWord.Range zeroRange = doc.Range(range.Start + index, range.Start + index + 1);
                zeroRange.Delete();
                removeCount++;
            }
            return removeCount > 0;
        }

        private static bool FixHeadingTrailingPeriod(MSWord.Range range)
        {
            string text = range.Text;
            int index = text.Length - 1;
            while (index >= 0 && char.IsWhiteSpace(text[index])) index--;
            if (index < 0) return false;

            if (text[index] == '。')
            {
                MSWord.Range periodRange = range.Duplicate;
                periodRange.Start = range.Start + index;
                periodRange.End = range.Start + index + 1;
                periodRange.Delete();
                return true;
            }
            if (text[index] == '．' || text[index] == '.')
            {
                MSWord.Range periodRange = range.Duplicate;
                periodRange.Start = range.Start + index;
                periodRange.End = range.Start + index + 1;
                periodRange.Delete();
                return true;
            }
            return false;
        }

        private static bool FixOrphanHeading(MSWord.Range range)
        {
            range.ParagraphFormat.KeepWithNext = -1;
            return true;
        }

        /// <summary>清除文档中全部隐藏文字（取消隐藏属性），返回取消隐藏的片段数。</summary>
        public static int UnhideAllText(MSWord.Document doc)
        {
            if (doc == null) return 0;

            int count = 0;
            try
            {
                MSWord.Range findRange = doc.Content;
                findRange.Find.ClearFormatting();
                findRange.Find.Font.Hidden = 1;
                int guard = 0;
                while (findRange.Find.Execute(string.Empty, false, false, false, false, false, true,
                           MSWord.WdFindWrap.wdFindStop, false, string.Empty, MSWord.WdReplace.wdReplaceNone))
                {
                    guard++;
                    findRange.Font.Hidden = 0;
                    count++;
                    findRange.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);
                    if (guard > 5000) break;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ComplianceAuditService.UnhideAllText: " + ex.Message);
            }
            return count;
        }

        /// <summary>
        /// 彻底删除文档中全部隐藏文字（而非取消隐藏），返回删除的片段数。
        /// 定稿脱敏时必须删除，避免隐藏内容被取消隐藏后泄露进正式文稿。
        /// </summary>
        public static int DeleteAllHiddenText(MSWord.Document doc)
        {
            if (doc == null) return 0;

            int count = 0;
            MSWord.Range findRange = null;
            try
            {
                findRange = doc.Content.Duplicate;
                findRange.Find.ClearFormatting();
                findRange.Find.Font.Hidden = 1;
                int guard = 0;
                while (findRange.Find.Execute(string.Empty, false, false, false, false, false, true,
                           MSWord.WdFindWrap.wdFindStop, false, string.Empty, MSWord.WdReplace.wdReplaceNone))
                {
                    guard++;
                    findRange.Delete();
                    count++;
                    if (guard > 5000) break;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ComplianceAuditService.DeleteAllHiddenText: " + ex.Message);
            }
            finally
            {
                if (findRange != null)
                {
                    try
                    {
                        findRange.Find.ClearFormatting();
                        findRange.Find.Font.Hidden = 0;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("ComplianceAuditService.DeleteAllHiddenText finally: " + ex.Message);
                    }
                }
            }
            return count;
        }
    }
}
