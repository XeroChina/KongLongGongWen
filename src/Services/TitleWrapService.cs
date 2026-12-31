using System;
using System.Collections.Generic;
using System.Diagnostics;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Models;

namespace 公文排版.Services
{
    /// <summary>
    /// Task B2：公文主标题梯形/菱形智能分行（纯 C# 算法 + Word 软回车写回）。
    /// </summary>
    public static class TitleWrapService
    {
        private static readonly string[] ProtectedWords = new string[]
        {
            "关于", "通知", "请示", "报告", "意见", "决定", "方案", "批复", "通报", "纪要",
            "办法", "工作", "管理", "实施", "印发", "转发", "加强", "做好", "推进", "开展",
            "建设", "发展", "改革", "安全", "监督", "检查", "专项", "行动", "计划", "规定",
            "条例", "制度", "会议", "精神", "委员会", "办公室", "人民政府", "有限公司",
            "生产", "整治", "优化", "提升", "财政"
        };

        /// <summary>纯 C# 梯形/菱形断行核心：返回分行后的各行文本。</summary>
        public static string[] ComputeTrapezoidLines(string rawTitle, int maxCharsPerLine = 20)
        {
            if (rawTitle == null) return new string[0];
            if (maxCharsPerLine < 4) maxCharsPerLine = 4;

            string text = rawTitle.Replace("\v", string.Empty).Replace("\u000b", string.Empty)
                .Replace("\r", string.Empty).Replace("\n", string.Empty)
                .Trim(' ', '\u3000', '\t', '\u00a0');
            if (text.Length == 0) return new string[0];

            double[] prefixWidth = BuildPrefixWidth(text);
            double totalWidth = prefixWidth[text.Length];
            if (totalWidth <= maxCharsPerLine + 0.0001)
            {
                return new string[] { text };
            }

            int lineCount = (int)Math.Ceiling(totalWidth / maxCharsPerLine);
            if (lineCount < 2) lineCount = 2;
            if (lineCount > 4) lineCount = 4;

            bool[] validCut = BuildValidCuts(text);
            int[] current = new int[lineCount];
            double bestScore = double.MaxValue;
            int[] bestCuts = null;

            SearchCuts(text, prefixWidth, validCut, maxCharsPerLine, lineCount, 0, 0, current, ref bestScore, ref bestCuts);

            if (bestCuts == null)
            {
                // 极端情况（超长不可断词）回退为按最大宽度贪心切分
                return GreedySplit(text, maxCharsPerLine);
            }

            List<string> lines = new List<string>();
            int start = 0;
            for (int i = 0; i < lineCount; i++)
            {
                int end = (i == lineCount - 1) ? text.Length : bestCuts[i];
                lines.Add(text.Substring(start, end - start));
                start = end;
            }
            return lines.ToArray();
        }

        /// <summary>对当前光标所在段落执行主标题智能分行（软回车 ^l，保留段尾回车与居中 0 缩进）。</summary>
        public static bool ApplySmartTitleWrap(MSWord.Application app, FormatPreset preset)
        {
            if (app == null) return false;
            if (app.Documents.Count == 0) return false;
            if (preset == null) preset = FormatPreset.CreateAgencyPracticeDefault();
            preset.EnsureDefaults();

            MSWord.Paragraph para = null;
            try
            {
                if (app.Selection.Paragraphs.Count >= 1)
                {
                    para = app.Selection.Paragraphs[1];
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TitleWrapService.ApplySmartTitleWrap paragraph: " + ex.Message);
            }
            if (para == null) return false;

            try
            {
                if (Convert.ToInt32(para.Range.Information[MSWord.WdInformation.wdWithInTable]) != 0)
                {
                    app.StatusBar = "当前段落位于表格内，已跳过主标题智能分行";
                    return false;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TitleWrapService.ApplySmartTitleWrap table check: " + ex.Message);
            }

            MSWord.Range content = para.Range.Duplicate;
            if (content.End > content.Start)
            {
                content.MoveEnd(MSWord.WdUnits.wdCharacter, -1);
            }

            string rawText = string.Empty;
            try
            {
                rawText = content.Text ?? string.Empty;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TitleWrapService.ApplySmartTitleWrap text: " + ex.Message);
            }

            string cleaned = rawText.Replace("\v", string.Empty).Replace("\u000b", string.Empty)
                .Replace("\r", string.Empty).Replace("\n", string.Empty)
                .Trim(' ', '\u3000', '\t', '\u00a0');
            if (cleaned.Length == 0)
            {
                app.StatusBar = "当前段落为空，请将光标置于主标题段落内";
                return false;
            }

            float titleSizePt = preset.DocTitle != null && preset.DocTitle.SizePt > 0f ? preset.DocTitle.SizePt : 22f;
            float usableWidthPt = 0f;
            try
            {
                MSWord.PageSetup ps = para.Range.Sections[1].PageSetup;
                usableWidthPt = ps.PageWidth - ps.LeftMargin - ps.RightMargin;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TitleWrapService.ApplySmartTitleWrap width: " + ex.Message);
            }

            int maxChars = 20;
            if (usableWidthPt > 0f && titleSizePt > 0f)
            {
                maxChars = (int)Math.Floor(usableWidthPt / titleSizePt);
            }
            if (maxChars < 14) maxChars = 14;
            if (maxChars > 28) maxChars = 28;

            string[] lines = ComputeTrapezoidLines(cleaned, maxChars);
            if (lines.Length <= 1)
            {
                app.StatusBar = "标题未超单行宽度，无需分行";
                return false;
            }

            bool applied = false;
            WordTransaction.Run(app, "主标题智能分行", delegate
            {
                // 使用软回车（\v / Word ^l）连接各行，保留段尾回车不合并下一段
                content.Text = string.Join("\v", lines);

                MSWord.ParagraphFormat pf = para.Format;
                pf.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphCenter;
                pf.LeftIndent = 0f;
                pf.CharacterUnitLeftIndent = 0f;
                pf.RightIndent = 0f;
                pf.CharacterUnitRightIndent = 0f;
                pf.FirstLineIndent = 0f;
                pf.CharacterUnitFirstLineIndent = 0f;

                try
                {
                    MSWord.Range updated = para.Range.Duplicate;
                    if (updated.End > updated.Start)
                    {
                        updated.MoveEnd(MSWord.WdUnits.wdCharacter, -1);
                    }
                    FontSpec spec = preset.DocTitle != null ? preset.DocTitle : new FontSpec("方正小标宋简体", 22f, false, false);
                    string latin = !string.IsNullOrWhiteSpace(preset.LatinFontName) ? preset.LatinFontName : "Times New Roman";
                    updated.Font.NameFarEast = spec.Name;
                    updated.Font.NameAscii = latin;
                    updated.Font.NameOther = latin;
                    updated.Font.Size = spec.SizePt > 0f ? spec.SizePt : 22f;
                    updated.Font.Bold = spec.Bold ? 1 : 0;
                    updated.Font.Italic = spec.Italic ? 1 : 0;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("TitleWrapService.ApplySmartTitleWrap font: " + ex.Message);
                }

                app.StatusBar = "主标题已智能分为 " + lines.Length + " 行（梯形/菱形，每行最多 " + maxChars + " 字）";
                applied = true;
            });

            return applied;
        }

        #region 内部算法

        private static double[] BuildPrefixWidth(string text)
        {
            double[] prefix = new double[text.Length + 1];
            prefix[0] = 0.0;
            for (int i = 0; i < text.Length; i++)
            {
                prefix[i + 1] = prefix[i] + CharWidth(text[i]);
            }
            return prefix;
        }

        private static double CharWidth(char c)
        {
            if (c <= 0x7F) return 0.55;
            return 1.0;
        }

        private static bool IsAsciiAlnum(char c)
        {
            if (c >= '0' && c <= '9') return true;
            if (c >= 'A' && c <= 'Z') return true;
            if (c >= 'a' && c <= 'z') return true;
            return false;
        }

        private static bool IsForbiddenLineStart(char c)
        {
            switch (c)
            {
                case '的':
                case '和':
                case '与':
                case '及':
                case '等':
                case '、':
                case '，':
                case ',':
                case '。':
                case '.':
                case '；':
                case ';':
                case '：':
                case ':':
                case '！':
                case '!':
                case '？':
                case '?':
                case '）':
                case ')':
                case '》':
                case '”':
                case '」':
                case '』':
                case '】':
                case '〉':
                    return true;
                default:
                    return false;
            }
        }

        private static bool IsForbiddenLineEnd(char c)
        {
            switch (c)
            {
                case '（':
                case '(':
                case '《':
                case '“':
                case '「':
                case '『':
                case '【':
                case '〈':
                    return true;
                default:
                    return false;
            }
        }

        private static bool[] BuildValidCuts(string text)
        {
            int n = text.Length;
            bool[] valid = new bool[n + 1];
            for (int i = 1; i < n; i++) valid[i] = true;

            // 连续数字/字母串内部禁止断开
            for (int i = 1; i < n; i++)
            {
                if (IsAsciiAlnum(text[i - 1]) && IsAsciiAlnum(text[i])) valid[i] = false;
            }

            // 常见公文高频词内部禁止断开
            for (int w = 0; w < ProtectedWords.Length; w++)
            {
                string word = ProtectedWords[w];
                int idx = 0;
                while ((idx = text.IndexOf(word, idx, StringComparison.Ordinal)) >= 0)
                {
                    for (int k = idx + 1; k < idx + word.Length; k++)
                    {
                        if (k < n) valid[k] = false;
                    }
                    idx++;
                }
            }

            // 行首/行尾禁用字符
            for (int i = 1; i < n; i++)
            {
                if (IsForbiddenLineStart(text[i])) valid[i] = false;
                if (IsForbiddenLineEnd(text[i - 1])) valid[i] = false;
            }

            return valid;
        }

        private static void SearchCuts(string text, double[] prefixWidth, bool[] validCut, int maxChars,
            int lineCount, int lineIndex, int start, int[] current, ref double bestScore, ref int[] bestCuts)
        {
            if (lineIndex == lineCount - 1)
            {
                double lastWidth = prefixWidth[text.Length] - prefixWidth[start];
                if (lastWidth > maxChars + 0.0001) return;
                double score = ScorePartition(text, prefixWidth, current, lineCount, maxChars);
                if (score < bestScore)
                {
                    bestScore = score;
                    bestCuts = new int[lineCount - 1];
                    for (int i = 0; i < lineCount - 1; i++) bestCuts[i] = current[i];
                }
                return;
            }

            int remainingLines = lineCount - lineIndex - 1;
            for (int cut = start + 1; cut < text.Length; cut++)
            {
                double width = prefixWidth[cut] - prefixWidth[start];
                if (width > maxChars + 0.0001) break;
                if (cut + remainingLines > text.Length) break;
                if (!validCut[cut]) continue;

                double remainingWidth = prefixWidth[text.Length] - prefixWidth[cut];
                if (remainingWidth > remainingLines * maxChars + 0.0001) continue;

                current[lineIndex] = cut;
                SearchCuts(text, prefixWidth, validCut, maxChars, lineCount, lineIndex + 1, cut, current, ref bestScore, ref bestCuts);
            }
        }

        private static double ScorePartition(string text, double[] prefixWidth, int[] cuts, int lineCount, int maxChars)
        {
            double[] widths = new double[lineCount];
            int start = 0;
            for (int i = 0; i < lineCount; i++)
            {
                int end = (i == lineCount - 1) ? text.Length : cuts[i];
                widths[i] = prefixWidth[end] - prefixWidth[start];
                if (widths[i] > maxChars + 0.0001) return double.MaxValue;
                start = end;
            }

            double score = 0.0;

            // 无 < 4 字孤尾/孤行
            for (int i = 0; i < lineCount; i++)
            {
                if (widths[i] < 4.0) score += 1000.0;
            }

            if (lineCount == 2)
            {
                score += Math.Abs(widths[0] - widths[1]) * 2.0;
                if (widths[1] > widths[0] + 0.5) score += 0.8;
            }
            else if (lineCount == 3)
            {
                bool diamond = widths[1] >= widths[0] - 0.01 && widths[1] >= widths[2] - 0.01;
                bool trapezoid = (widths[0] >= widths[1] - 0.01 && widths[1] >= widths[2] - 0.01) ||
                                 (widths[0] <= widths[1] + 0.01 && widths[1] <= widths[2] + 0.01);
                if (diamond)
                {
                    score += Math.Abs(widths[1] - widths[0]) * 0.6 +
                             Math.Abs(widths[1] - widths[2]) * 0.6 +
                             Math.Abs(widths[0] - widths[2]) * 0.5;
                }
                else if (trapezoid)
                {
                    score += Math.Abs(widths[0] - widths[1]) * 1.2 + Math.Abs(widths[1] - widths[2]) * 1.2;
                }
                else
                {
                    score += 12.0 + Math.Abs(widths[0] - widths[1]) + Math.Abs(widths[1] - widths[2]);
                }
            }
            else
            {
                for (int i = 0; i + 1 < lineCount; i++)
                {
                    score += Math.Abs(widths[i] - widths[i + 1]) * 1.2;
                }
            }

            // 词组边界加分：关于后、的后、顿号/逗号后、印发前
            for (int i = 0; i < lineCount - 1; i++)
            {
                int cut = cuts[i];
                if (cut >= 2 && text.Substring(cut - 2, 2) == "关于") score -= 8.0;
                if (cut >= 1 && text[cut - 1] == '的') score -= 6.0;
                if (cut >= 1 && (text[cut - 1] == '、' || text[cut - 1] == '，')) score -= 6.0;
                if (cut + 2 <= text.Length && text.Substring(cut, 2) == "印发") score -= 6.0;
            }

            return score;
        }

        private static string[] GreedySplit(string text, int maxChars)
        {
            List<string> lines = new List<string>();
            int pos = 0;
            while (pos < text.Length)
            {
                int end = pos;
                double width = 0.0;
                while (end < text.Length)
                {
                    double cw = CharWidth(text[end]);
                    if (width + cw > maxChars + 0.0001 && end > pos) break;
                    width += cw;
                    end++;
                }
                if (end == pos) end = pos + 1;
                lines.Add(text.Substring(pos, end - pos));
                pos = end;
            }
            return lines.ToArray();
        }

        #endregion
    }
}
