using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Models;

namespace 公文排版.Services
{
    /// <summary>版记配置。</summary>
    public class BanjiConfig
    {
        /// <summary>抄送机关（双行版记时使用）</summary>
        public string CcTargets { get; set; }
        /// <summary>印发机关</summary>
        public string PrintOrg { get; set; }
        /// <summary>印发日期</summary>
        public DateTime PrintDate { get; set; }
        /// <summary>是否使用中文大写日期</summary>
        public bool UseChineseDate { get; set; }
        /// <summary>是否为双行版记（含抄送行）</summary>
        public bool DoubleLine { get; set; }
        /// <summary>双面打印模式：末页为奇数时自动补分页符落偶数页</summary>
        public bool DuplexEvenPage { get; set; }

        public BanjiConfig()
        {
            CcTargets = string.Empty;
            PrintOrg = string.Empty;
            PrintDate = DateTime.Today;
            UseChineseDate = false;
            DoubleLine = true;
            DuplexEvenPage = false;
        }
    }

    /// <summary>
    /// Task C2：落款与中文大写日期、可视化版记沉底、增强页码。
    /// </summary>
    public static class ClosingAndFooterService
    {
        private static readonly string[] ChineseDigits = new string[]
        {
            "\u3007", "一", "二", "三", "四", "五", "六", "七", "八", "九"
        };
        private static readonly Regex ArabicDateRegex = new Regex(
            @"^\d{4}年\d{1,2}月\d{1,2}日$", RegexOptions.Compiled);

        private static readonly Regex ChineseDateRegex = new Regex(
            @"^[一二三四五六七八九\u3007]{4}年[一二三四五六七八九十]{1,2}月[一二三四五六七八九十]{1,3}日$", RegexOptions.Compiled);

        /// <summary>
        /// 将公历日期转换为公文中文大写日期（年份逐位用 〇 U+3007）。
        /// </summary>
        public static string FormatChineseUpperDate(DateTime date)
        {
            StringBuilder sb = new StringBuilder();
            string year = date.Year.ToString();
            for (int i = 0; i < year.Length; i++)
            {
                int d = year[i] - '0';
                if (d >= 0 && d <= 9) sb.Append(ChineseDigits[d]);
            }
            sb.Append("年");
            sb.Append(NumberToChinese(date.Month));
            sb.Append("月");
            sb.Append(NumberToChinese(date.Day));
            sb.Append("日");
            return sb.ToString();
        }

        private static string NumberToChinese(int n)
        {
            if (n <= 0) return ChineseDigits[0];
            if (n < 10) return ChineseDigits[n];
            if (n == 10) return "十";
            if (n < 20) return "十" + ChineseDigits[n - 10];
            int tens = n / 10;
            int ones = n % 10;
            string result = ChineseDigits[tens] + "十";
            if (ones > 0) result += ChineseDigits[ones];
            return result;
        }

        /// <summary>公历阿拉伯数字日期：2026年12月30日（月日无前导零）。</summary>
        public static string FormatArabicDate(DateTime date)
        {
            return date.Year.ToString() + "年" + date.Month.ToString() + "月" + date.Day.ToString() + "日";
        }

        /// <summary>
        /// 按 GB/T 9704—2012 §7.3.5 计算落款机关与成文日期的右缩进字符数：
        /// 基准右空四字，较短一方增加 (maxVisualLen - selfVisualLen) / 2 字符使两者以长者居中对称。
        /// </summary>
        public static void ComputeClosingRightIndents(IList<string> orgLines, string dateLine,
            out List<float> orgRightIndentsChars, out float dateRightIndentChars)
        {
            orgRightIndentsChars = new List<float>();
            dateRightIndentChars = 4f;

            float maxLen = 0f;
            if (orgLines != null)
            {
                for (int i = 0; i < orgLines.Count; i++)
                {
                    float l = VisualLength(orgLines[i]);
                    if (l > maxLen) maxLen = l;
                }
            }
            float dateLen = VisualLength(dateLine);
            if (dateLen > maxLen) maxLen = dateLen;

            if (orgLines != null)
            {
                for (int i = 0; i < orgLines.Count; i++)
                {
                    float self = VisualLength(orgLines[i]);
                    orgRightIndentsChars.Add(4f + (maxLen - self) / 2f);
                }
            }
            dateRightIndentChars = 4f + (maxLen - dateLen) / 2f;
        }

        private static float VisualLength(string text)
        {
            if (string.IsNullOrEmpty(text)) return 0f;
            float len = 0f;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c == '\r' || c == '\n' || c == '\v') continue;
                len += (c <= 0x007f) ? 0.55f : 1.0f;
            }
            return len;
        }

        /// <summary>在光标处插入中文大写日期（3 号仿宋）。</summary>
        public static void InsertChineseDate(MSWord.Application app, DateTime date, FormatPreset preset)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;
            if (preset == null) preset = FormatPreset.CreateAgencyPracticeDefault();
            preset.EnsureDefaults();

            string text = FormatChineseUpperDate(date);
            string latin = preset.LatinFontName;

            WordTransaction.Run(app, "插入中文大写日期", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                MSWord.Selection sel = app.Selection;
                int start = sel.Range.Start;
                sel.TypeText(text);
                try
                {
                    MSWord.Range inserted = doc.Range(start, start + text.Length);
                    ApplyBodyFont(inserted, preset, latin);
                    inserted.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphLeft;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("InsertChineseDate font: " + ex.Message);
                }
                app.StatusBar = "已插入中文大写日期：" + text;
            });
        }

        /// <summary>
        /// 对选区或文末的落款机关（支持联合多行）与成文日期，按国标右缩进对齐。
        /// </summary>
        public static void AlignClosingAndDate(MSWord.Application app, FormatPreset preset)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;
            if (preset == null) preset = FormatPreset.CreateAgencyPracticeDefault();
            preset.EnsureDefaults();

            WordTransaction.Run(app, "落款与成文日期对齐", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                MSWord.Selection sel = app.Selection;
                bool hasSelection = sel.Characters.Count > 1;

                MSWord.Range targetRange;
                if (hasSelection)
                {
                    targetRange = sel.Range.Duplicate;
                }
                else
                {
                    // 取文末 6 个非空段落作为落款候选
                    targetRange = GetTailParagraphsRange(doc, 6);
                }
                if (targetRange == null) return;

                List<MSWord.Paragraph> paras = new List<MSWord.Paragraph>();
                try
                {
                    foreach (MSWord.Paragraph p in targetRange.Paragraphs)
                    {
                        if (p == null) continue;
                        string t = CleanParaText(p.Range.Text);
                        if (t.Length == 0) continue;
                        paras.Add(p);
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("ClosingAndFooterService.AlignClosingAndDate collect: " + ex.Message);
                }
                if (paras.Count == 0) return;

                // 最后一个匹配日期格式的段落作为成文日期
                int dateIdx = -1;
                for (int i = paras.Count - 1; i >= 0; i--)
                {
                    string t = CleanParaText(paras[i].Range.Text);
                    if (ArabicDateRegex.IsMatch(t) || ChineseDateRegex.IsMatch(t))
                    {
                        dateIdx = i;
                        break;
                    }
                }
                if (dateIdx < 0)
                {
                    app.StatusBar = "未识别到成文日期段落，请在选区末尾包含成文日期";
                    return;
                }

                // 日期上方连续的非空短段作为落款机关（最多 3 行）
                List<string> orgLines = new List<string>();
                List<MSWord.Paragraph> orgParas = new List<MSWord.Paragraph>();
                for (int i = dateIdx - 1; i >= 0 && orgParas.Count < 3; i--)
                {
                    string t = CleanParaText(paras[i].Range.Text);
                    if (t.Length == 0) break;
                    if (t.EndsWith("。") || t.EndsWith("；") || t.EndsWith("！") || t.EndsWith("？")) break;
                    orgParas.Insert(0, paras[i]);
                    orgLines.Insert(0, t);
                }

                string dateLine = CleanParaText(paras[dateIdx].Range.Text);
                List<float> orgIndents;
                float dateIndent;
                ComputeClosingRightIndents(orgLines, dateLine, out orgIndents, out dateIndent);

                string latin = preset.LatinFontName;
                for (int i = 0; i < orgParas.Count; i++)
                {
                    ApplyClosingParagraph(orgParas[i].Range, preset, latin, orgIndents[i]);
                }
                ApplyClosingParagraph(paras[dateIdx].Range, preset, latin, dateIndent);

                app.StatusBar = "已完成落款对齐（机关 " + orgParas.Count + " 行 + 成文日期）";
            });
        }

        private static void ApplyClosingParagraph(MSWord.Range range, FormatPreset preset, string latin, float rightIndentChars)
        {
            try
            {
                ApplyBodyFont(range, preset, latin);
                range.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphRight;
                range.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                range.ParagraphFormat.CharacterUnitLeftIndent = 0f;
                range.ParagraphFormat.CharacterUnitRightIndent = rightIndentChars;
                range.ParagraphFormat.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceExactly;
                range.ParagraphFormat.LineSpacing = 28f;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ClosingAndFooterService.ApplyClosingParagraph: " + ex.Message);
            }
        }

        private static MSWord.Range GetTailParagraphsRange(MSWord.Document doc, int count)
        {
            try
            {
                MSWord.Range all = doc.Content;
                int end = all.End;
                int start = all.Start;
                MSWord.Range r = doc.Range(Math.Max(start, end - 400), end);
                return r;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ClosingAndFooterService.GetTailParagraphsRange: " + ex.Message);
                return null;
            }
        }

        private static string CleanParaText(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return string.Empty;
            return raw.Replace("\r", string.Empty).Replace("\n", string.Empty).Replace("\v", string.Empty)
                .Trim(' ', '\u3000', '\t', '\u00a0');
        }

        private static void ApplyBodyFont(MSWord.Range range, FormatPreset preset, string latin)
        {
            if (range == null) return;
            FontSpec body = (preset != null && preset.BodyText != null) ? preset.BodyText : new FontSpec("仿宋", 16f, false, false);
            try
            {
                range.Font.NameFarEast = body.Name;
                range.Font.NameAscii = latin;
                range.Font.NameOther = latin;
                range.Font.Size = PresetService.NormalizePointSize(body.SizePt);
                range.Font.Bold = body.Bold ? 1 : 0;
                range.Font.Italic = body.Italic ? 1 : 0;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ClosingAndFooterService.ApplyBodyFont: " + ex.Message);
            }
        }

        /// <summary>
        /// 生成版记表格并自动沉底至末页底端（可选双面打印模式落偶数页）。
        /// </summary>
        public static void InsertBanji(MSWord.Application app, BanjiConfig config, FormatPreset preset)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;
            if (config == null) config = new BanjiConfig();
            if (preset == null) preset = FormatPreset.CreateAgencyPracticeDefault();
            preset.EnsureDefaults();

            WordTransaction.Run(app, "生成并沉底版记", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                MSWord.Selection sel = app.Selection;

                // 光标移动到文末
                MSWord.Range endRange = doc.Content;
                endRange.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);
                endRange.Select();
                sel = app.Selection;

                float usableWidth = GetUsableWidth(doc);
                float lineHeight = 28f;
                int rows = config.DoubleLine ? 2 : 1;
                int neededLines = rows + 1; // 版记前留 1 个空行

                // 当前末页剩余可用行数：不足则先分页
                int availableLines = EstimateRemainingLines(app, doc, lineHeight);
                if (availableLines < neededLines)
                {
                    sel.InsertBreak(MSWord.WdBreakType.wdPageBreak);
                    availableLines = EstimateRemainingLines(app, doc, lineHeight);
                }

                // 双面打印模式：若即将放置版记的页码为奇数页，先补一页落入偶数页
                if (config.DuplexEvenPage)
                {
                    try
                    {
                        int curPages = doc.ComputeStatistics(MSWord.WdStatistic.wdStatisticPages);
                        if (curPages % 2 == 1)
                        {
                            sel.InsertBreak(MSWord.WdBreakType.wdPageBreak);
                            availableLines = EstimateRemainingLines(app, doc, lineHeight);
                        }
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("InsertBanji duplex: " + ex.Message);
                    }
                }

                int blankLines = Math.Max(0, availableLines - neededLines - 1);
                for (int i = 0; i < blankLines; i++)
                {
                    sel.TypeText("\r");
                }

                // 建表
                MSWord.Range tableRange = sel.Range.Duplicate;
                tableRange.Collapse(MSWord.WdCollapseDirection.wdCollapseStart);
                MSWord.Table table = doc.Tables.Add(tableRange, rows, 2);

                try
                {
                    table.Borders.Enable = 0;
                }
                catch (Exception ex) { Debug.WriteLine("InsertBanji borders off: " + ex.Message); }

                // 表格宽度撑满版心
                try
                {
                    table.AutoFitBehavior(MSWord.WdAutoFitBehavior.wdAutoFitWindow);
                    table.PreferredWidthType = MSWord.WdPreferredWidthType.wdPreferredWidthPoints;
                    table.PreferredWidth = usableWidth;
                    table.Rows.Alignment = MSWord.WdRowAlignment.wdAlignRowCenter;
                }
                catch (Exception ex) { Debug.WriteLine("InsertBanji width: " + ex.Message); }

                // 边框：顶线、底线 1pt；内横线 0.75pt；无左右与内竖线
                try
                {
                    MSWord.Borders borders = table.Borders;
                    SetTableBorder(borders, MSWord.WdBorderType.wdBorderTop, MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth100pt);
                    SetTableBorder(borders, MSWord.WdBorderType.wdBorderBottom, MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth100pt);
                    SetTableBorder(borders, MSWord.WdBorderType.wdBorderHorizontal, MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth075pt);
                    SetTableBorder(borders, MSWord.WdBorderType.wdBorderLeft, MSWord.WdLineStyle.wdLineStyleNone, MSWord.WdLineWidth.wdLineWidth050pt);
                    SetTableBorder(borders, MSWord.WdBorderType.wdBorderRight, MSWord.WdLineStyle.wdLineStyleNone, MSWord.WdLineWidth.wdLineWidth050pt);
                    SetTableBorder(borders, MSWord.WdBorderType.wdBorderVertical, MSWord.WdLineStyle.wdLineStyleNone, MSWord.WdLineWidth.wdLineWidth050pt);
                }
                catch (Exception ex) { Debug.WriteLine("InsertBanji borders: " + ex.Message); }

                string dateText = config.UseChineseDate
                    ? FormatChineseUpperDate(config.PrintDate)
                    : FormatArabicDate(config.PrintDate);

                try
                {
                    if (config.DoubleLine)
                    {
                        // 第 1 行合并单元格放抄送机关
                        MSWord.Cell c1 = table.Cell(1, 1);
                        MSWord.Cell c2 = table.Cell(1, 2);
                        c1.Merge(c2);
                        MSWord.Cell cc = table.Cell(1, 1);
                        cc.Range.Text = "抄送：" + (config.CcTargets ?? string.Empty).Trim() + "。";
                        ApplyBanjiCellFont(cc.Range, preset);
                        cc.Range.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphLeft;
                        cc.VerticalAlignment = MSWord.WdCellVerticalAlignment.wdCellAlignVerticalCenter;

                        // 第 2 行：左列印发机关，右列日期+印发
                        MSWord.Cell left = table.Cell(2, 1);
                        left.Range.Text = (config.PrintOrg ?? string.Empty).Trim();
                        ApplyBanjiCellFont(left.Range, preset);
                        left.Range.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphLeft;
                        left.VerticalAlignment = MSWord.WdCellVerticalAlignment.wdCellAlignVerticalCenter;

                        MSWord.Cell right = table.Cell(2, 2);
                        right.Range.Text = dateText + "印发";
                        ApplyBanjiCellFont(right.Range, preset);
                        right.Range.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphRight;
                        right.VerticalAlignment = MSWord.WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                    }
                    else
                    {
                        MSWord.Cell left = table.Cell(1, 1);
                        left.Range.Text = (config.PrintOrg ?? string.Empty).Trim();
                        ApplyBanjiCellFont(left.Range, preset);
                        left.Range.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphLeft;
                        left.VerticalAlignment = MSWord.WdCellVerticalAlignment.wdCellAlignVerticalCenter;

                        MSWord.Cell right = table.Cell(1, 2);
                        right.Range.Text = dateText + "印发";
                        ApplyBanjiCellFont(right.Range, preset);
                        right.Range.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphRight;
                        right.VerticalAlignment = MSWord.WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("InsertBanji cell content: " + ex.Message);
                }

                // 双面打印模式的分页判断已在建表前完成（见上方）

                app.StatusBar = "已生成" + (config.DoubleLine ? "双行" : "单行") + "版记（" + dateText + "）";
            });
        }

        private static void SetTableBorder(MSWord.Borders borders, MSWord.WdBorderType borderType,
            MSWord.WdLineStyle style, MSWord.WdLineWidth width)
        {
            try
            {
                MSWord.Border b = borders[borderType];
                b.LineStyle = style;
                if (style != MSWord.WdLineStyle.wdLineStyleNone)
                {
                    b.LineWidth = width;
                    b.Color = MSWord.WdColor.wdColorAutomatic;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ClosingAndFooterService.SetTableBorder: " + ex.Message);
            }
        }

        private static void ApplyBanjiCellFont(MSWord.Range range, FormatPreset preset)
        {
            if (range == null) return;
            FontSpec banji = (preset != null && preset.BanjiText != null) ? preset.BanjiText : new FontSpec("仿宋", 14f, false, false);
            string latin = (preset != null && !string.IsNullOrWhiteSpace(preset.LatinFontName)) ? preset.LatinFontName : "Times New Roman";
            try
            {
                range.Font.NameFarEast = string.IsNullOrWhiteSpace(banji.Name) ? "仿宋" : banji.Name;
                range.Font.NameAscii = latin;
                range.Font.NameOther = latin;
                range.Font.Size = PresetService.NormalizePointSize(banji.SizePt > 0f ? banji.SizePt : 14f);
                range.Font.Bold = banji.Bold ? 1 : 0;
                range.Font.Italic = banji.Italic ? 1 : 0;
                range.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                range.ParagraphFormat.CharacterUnitLeftIndent = 0f;
                range.ParagraphFormat.CharacterUnitRightIndent = 0f;
                range.ParagraphFormat.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceSingle;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ClosingAndFooterService.ApplyBanjiCellFont: " + ex.Message);
            }
        }

        private static int EstimateRemainingLines(MSWord.Application app, MSWord.Document doc, float lineHeight)
        {
            try
            {
                MSWord.PageSetup ps = doc.Sections[doc.Sections.Count].PageSetup;
                MSWord.Range endRange = doc.Bookmarks["\\EndOfDoc"].Range.Duplicate;
                float pos = 0f;
                try
                {
                    object info = endRange.Information[MSWord.WdInformation.wdVerticalPositionRelativeToPage];
                    if (info != null) pos = Convert.ToSingle(info);
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("EstimateRemainingLines position: " + ex.Message);
                }
                // 垂直位置相对纸张顶部，故只需减去下边距
                float bottomLimit = ps.PageHeight - ps.BottomMargin;
                float remaining = bottomLimit - pos;
                if (remaining < 0f) remaining = 0f;
                return (int)Math.Floor(remaining / lineHeight);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("EstimateRemainingLines: " + ex.Message);
                return 10;
            }
        }

        private static float GetUsableWidth(MSWord.Document doc)
        {
            try
            {
                MSWord.PageSetup ps = doc.Sections[doc.Sections.Count].PageSetup;
                return ps.PageWidth - ps.LeftMargin - ps.RightMargin;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ClosingAndFooterService.GetUsableWidth: " + ex.Message);
                return 0f;
            }
        }

        /// <summary>
        /// 增强页码：4 号半角宋体 — 1 —，支持奇偶页外侧对齐、跳过封面编页与横向节适配。
        /// </summary>
        public static void InsertEnhancedPageNumber(MSWord.Application app, FormatPreset preset,
            bool oddEvenOutside, bool skipCoverPage, bool handleLandscapeSection)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;
            if (preset == null) preset = FormatPreset.CreateAgencyPracticeDefault();
            preset.EnsureDefaults();

            WordTransaction.Run(app, "增强页码", delegate
            {
                MSWord.Document doc = app.ActiveDocument;

                try
                {
                    if (doc.ActiveWindow.ActivePane.View.Type == MSWord.WdViewType.wdNormalView ||
                        doc.ActiveWindow.ActivePane.View.Type == MSWord.WdViewType.wdOutlineView)
                    {
                        doc.ActiveWindow.ActivePane.View.Type = MSWord.WdViewType.wdPrintView;
                    }
                }
                catch (Exception ex) { Debug.WriteLine("InsertEnhancedPageNumber view: " + ex.Message); }

                int sectionCount = doc.Sections.Count;
                int count = 0;
                for (int i = 1; i <= sectionCount; i++)
                {
                    MSWord.Section s = null;
                    try { s = doc.Sections[i]; } catch (Exception ex) { Debug.WriteLine("InsertEnhancedPageNumber section: " + ex.Message); continue; }
                    if (s == null) continue;

                    try
                    {
                        bool isLandscape = false;
                        try
                        {
                            isLandscape = s.PageSetup.Orientation == MSWord.WdOrientation.wdOrientLandscape;
                        }
                        catch (Exception ex) { Debug.WriteLine("InsertEnhancedPageNumber orientation: " + ex.Message); }

                        bool landscapeIndependent = handleLandscapeSection && isLandscape;
                        if (landscapeIndependent)
                        {
                            try { s.Footers[MSWord.WdHeaderFooterIndex.wdHeaderFooterPrimary].LinkToPrevious = false; } catch { }
                            try { s.Footers[MSWord.WdHeaderFooterIndex.wdHeaderFooterEvenPages].LinkToPrevious = false; } catch { }
                            try { s.Footers[MSWord.WdHeaderFooterIndex.wdHeaderFooterFirstPage].LinkToPrevious = false; } catch { }
                        }

                        s.PageSetup.OddAndEvenPagesHeaderFooter = oddEvenOutside ? -1 : 0;

                        if (oddEvenOutside)
                        {
                            // 奇数页居右（外侧），偶数页居左（外侧）
                            BuildPageNumberFooter(s.Footers[MSWord.WdHeaderFooterIndex.wdHeaderFooterPrimary],
                                MSWord.WdParagraphAlignment.wdAlignParagraphRight, 0f, 1f);
                            BuildPageNumberFooter(s.Footers[MSWord.WdHeaderFooterIndex.wdHeaderFooterEvenPages],
                                MSWord.WdParagraphAlignment.wdAlignParagraphLeft, 1f, 0f);
                        }
                        else
                        {
                            BuildPageNumberFooter(s.Footers[MSWord.WdHeaderFooterIndex.wdHeaderFooterPrimary],
                                MSWord.WdParagraphAlignment.wdAlignParagraphCenter, 0f, 0f);
                        }

                        // 跳过封面编页：封面节（第 1 节）首页隐藏页码
                        if (skipCoverPage && i == 1)
                        {
                            s.PageSetup.DifferentFirstPageHeaderFooter = -1;
                            try
                            {
                                MSWord.HeaderFooter firstFooter = s.Footers[MSWord.WdHeaderFooterIndex.wdHeaderFooterFirstPage];
                                firstFooter.LinkToPrevious = false;
                                firstFooter.Range.Text = string.Empty;
                            }
                            catch (Exception ex) { Debug.WriteLine("InsertEnhancedPageNumber skipCover: " + ex.Message); }
                        }

                        if (landscapeIndependent)
                        {
                            try
                            {
                                // 横向节页脚保持独立位置，避免继承纵向页脚设置
                                MSWord.HeaderFooter lf = s.Footers[MSWord.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                                lf.Range.ParagraphFormat.CharacterUnitRightIndent = 1f;
                                lf.Range.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                            }
                            catch (Exception ex) { Debug.WriteLine("InsertEnhancedPageNumber landscape: " + ex.Message); }
                        }

                        count++;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("InsertEnhancedPageNumber section loop: " + ex.Message);
                    }
                }

                try
                {
                    doc.ActiveWindow.ActivePane.View.SeekView = MSWord.WdSeekView.wdSeekMainDocument;
                }
                catch (Exception ex) { Debug.WriteLine("InsertEnhancedPageNumber seek: " + ex.Message); }

                app.StatusBar = "已规范 " + count + " 个节的页码"
                    + (skipCoverPage ? "（已跳过封面）" : string.Empty)
                    + (handleLandscapeSection ? "（已适配横向节）" : string.Empty);
            });
        }

        private static void BuildPageNumberFooter(MSWord.HeaderFooter footer,
            MSWord.WdParagraphAlignment align, float leftChars, float rightChars)
        {
            if (footer == null) return;
            try
            {
                MSWord.Range fr = footer.Range;
                fr.Text = new string(new char[] { '\u2014', ' ' }); // "— "
                fr.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);
                fr.Fields.Add(fr, MSWord.WdFieldType.wdFieldEmpty, "PAGE \\* Arabic", false);

                MSWord.Range tail = footer.Range;
                tail.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);
                tail.InsertBefore(" \u2014");

                MSWord.Range whole = footer.Range;
                whole.Font.NameFarEast = "宋体";
                whole.Font.NameAscii = "宋体";
                whole.Font.NameOther = "宋体";
                whole.Font.Size = 14f;
                whole.Font.Bold = 0;
                whole.Font.Italic = 0;
                whole.ParagraphFormat.Alignment = align;
                whole.ParagraphFormat.CharacterUnitLeftIndent = leftChars;
                whole.ParagraphFormat.CharacterUnitRightIndent = rightChars;
                whole.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ClosingAndFooterService.BuildPageNumberFooter: " + ex.Message);
            }
        }
    }
}
