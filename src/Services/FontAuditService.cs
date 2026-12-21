using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Text;
using System.Text;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Models;

namespace 公文排版.Services
{
    public class MissingFontInfo
    {
        public string ElementName { get; set; }
        public string ExpectedFont { get; set; }
        public string SuggestedFallback { get; set; }
    }

    public static class FontAuditService
    {
        private static readonly Dictionary<string, string> FallbackMap =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "方正小标宋简体", "黑体 或 方正小标宋_GBK" },
                { "方正小标宋_GBK", "方正小标宋简体 或 黑体" },
                { "仿宋_GB2312", "仿宋 或 方正仿宋_GBK" },
                { "方正仿宋_GBK", "仿宋 或 仿宋_GB2312" },
                { "楷体_GB2312", "楷体 或 方正楷体_GBK" },
                { "方正楷体_GBK", "楷体 或 楷体_GB2312" },
                { "Times New Roman", "Calibri 或 Arial" }
            };

        public static HashSet<string> GetInstalledFonts()
        {
            HashSet<string> set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (InstalledFontCollection ifc = new InstalledFontCollection())
            {
                foreach (FontFamily ff in ifc.Families)
                {
                    if (!string.IsNullOrEmpty(ff.Name))
                    {
                        set.Add(ff.Name);
                    }
                }
            }
            return set;
        }

        public static List<MissingFontInfo> CheckPresetFonts(FormatPreset preset)
        {
            List<MissingFontInfo> missing = new List<MissingFontInfo>();
            if (preset == null) return missing;

            HashSet<string> installed = GetInstalledFonts();
            CheckOne(missing, installed, "公文主标题", preset.DocTitle != null ? preset.DocTitle.Name : null);
            CheckOne(missing, installed, "一级标题", preset.Heading1 != null ? preset.Heading1.Name : null);
            CheckOne(missing, installed, "二级标题", preset.Heading2 != null ? preset.Heading2.Name : null);
            CheckOne(missing, installed, "三级标题", preset.Heading3 != null ? preset.Heading3.Name : null);
            CheckOne(missing, installed, "四级标题", preset.Heading4 != null ? preset.Heading4.Name : null);
            CheckOne(missing, installed, "正文", preset.BodyText != null ? preset.BodyText.Name : null);
            CheckOne(missing, installed, "版头要素", preset.HeaderElement != null ? preset.HeaderElement.Name : null);
            CheckOne(missing, installed, "签发人姓名", preset.SignerName != null ? preset.SignerName.Name : null);
            CheckOne(missing, installed, "版记文字", preset.BanjiText != null ? preset.BanjiText.Name : null);
            CheckOne(missing, installed, "页码", preset.PageNumber != null ? preset.PageNumber.Name : null);
            CheckOne(missing, installed, "西文/数字字体", preset.LatinFontName);
            return missing;
        }

        private static void CheckOne(List<MissingFontInfo> missing, HashSet<string> installed, string label, string fontName)
        {
            if (string.IsNullOrWhiteSpace(fontName)) return;
            if (installed.Contains(fontName)) return;

            string fallback;
            if (!FallbackMap.TryGetValue(fontName, out fallback))
            {
                fallback = "宋体 / 黑体（请至“关于->高级功能”调整）";
            }

            missing.Add(new MissingFontInfo
            {
                ElementName = label,
                ExpectedFont = fontName,
                SuggestedFallback = fallback
            });
        }

        public static string BuildDiagnosticSummary(FormatPreset preset, List<MissingFontInfo> missing)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("当前方案：" + (preset != null ? preset.DisplayName : "未知"));
            sb.AppendLine("序号模式：" + (preset != null && preset.NumberingMode == TitleNumberingMode.WordList ? "Word 自动编号" : "纯文本序号（推荐）"));
            sb.AppendLine();

            if (missing == null || missing.Count == 0)
            {
                sb.AppendLine("检查结果：所有预设公文字体均已在本机安装，可正常排版与导出 PDF。");
                return sb.ToString();
            }

            sb.AppendLine("发现 " + missing.Count + " 项预设字体未在本机安装（可能导致 Word 静默回退）：");
            for (int i = 0; i < missing.Count; i++)
            {
                MissingFontInfo item = missing[i];
                sb.AppendFormat("• {0}：{1}  → 建议替代：{2}\r\n", item.ElementName, item.ExpectedFont, item.SuggestedFallback);
            }
            sb.AppendLine();
            sb.AppendLine("提示：若已安装仍未识别，请右键字体文件选择“为所有用户安装”，并重启 Word。");
            return sb.ToString();
        }

        /// <summary>
        /// 按指定字体批量替换文档字体，支持覆盖页眉页脚/文本框并可按最小字号保护三号一级标题。
        /// </summary>
        public static int ReplaceFont(
            MSWord.Document doc,
            string oldFont,
            string newFont,
            bool farEastOnly,
            bool includeAllStories,
            float minSizePt = 0f)
        {
            if (doc == null || string.IsNullOrWhiteSpace(oldFont) || string.IsNullOrWhiteSpace(newFont))
            {
                return 0;
            }

            int changedCount = 0;
            if (!includeAllStories)
            {
                changedCount += ReplaceInRange(doc.Content, oldFont, newFont, farEastOnly, minSizePt);
                return changedCount;
            }

            foreach (MSWord.Range story in doc.StoryRanges)
            {
                MSWord.Range current = story;
                while (current != null)
                {
                    changedCount += ReplaceInRange(current, oldFont, newFont, farEastOnly, minSizePt);
                    current = current.NextStoryRange;
                }
            }

            try
            {
                foreach (MSWord.Shape shape in doc.Shapes)
                {
                    if (shape.TextFrame != null && shape.TextFrame.HasText != 0)
                    {
                        changedCount += ReplaceInRange(shape.TextFrame.TextRange, oldFont, newFont, farEastOnly, minSizePt);
                    }
                }
            }
            catch
            {
                // 个别组合图形/只读对象不支持 HasText 访问，跳过即可
            }

            return changedCount;
        }

        private static int ReplaceInRange(
            MSWord.Range range,
            string oldFont,
            string newFont,
            bool farEastOnly,
            float minSizePt)
        {
            if (range == null) return 0;

            if (minSizePt <= 0f)
            {
                MSWord.Find find = range.Duplicate.Find;
                find.ClearFormatting();
                find.Replacement.ClearFormatting();
                find.Text = "";
                find.Replacement.Text = "";
                find.Format = true;
                find.Forward = true;
                find.Wrap = MSWord.WdFindWrap.wdFindStop;
                if (farEastOnly)
                {
                    find.Font.NameFarEast = oldFont;
                    find.Replacement.Font.NameFarEast = newFont;
                }
                else
                {
                    find.Font.Name = oldFont;
                    find.Replacement.Font.Name = newFont;
                }
                bool matched = find.Execute(Replace: MSWord.WdReplace.wdReplaceAll);
                find.ClearFormatting();
                find.Replacement.ClearFormatting();
                return matched ? 1 : 0;
            }

            // 保护小字号标题（例如仅替换 >= 20pt 的二号黑体主标题，避免误伤 16pt 三号一级标题）
            int updated = 0;
            MSWord.Range search = range.Duplicate;
            search.Find.ClearFormatting();
            search.Find.Text = "";
            search.Find.Format = true;
            search.Find.Forward = true;
            search.Find.Wrap = MSWord.WdFindWrap.wdFindStop;
            if (farEastOnly)
            {
                search.Find.Font.NameFarEast = oldFont;
            }
            else
            {
                search.Find.Font.Name = oldFont;
            }

            while (search.Find.Execute())
            {
                float size = search.Font.Size;
                if (size >= minSizePt && size < 9999f)
                {
                    if (farEastOnly)
                    {
                        search.Font.NameFarEast = newFont;
                    }
                    else
                    {
                        search.Font.Name = newFont;
                    }
                    updated++;
                }
                else
                {
                    // 若混合了多种字号，回退至逐段判断
                    foreach (MSWord.Paragraph p in search.Paragraphs)
                    {
                        float pSize = p.Range.Font.Size;
                        if (pSize >= minSizePt && pSize < 9999f)
                        {
                            if (farEastOnly)
                            {
                                p.Range.Font.NameFarEast = newFont;
                            }
                            else
                            {
                                p.Range.Font.Name = newFont;
                            }
                            updated++;
                        }
                    }
                }
                search.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);
                if (search.End >= range.End) break;
            }

            search.Find.ClearFormatting();
            return updated;
        }

        public static void ReplaceAsciiCharTypeFont(
            MSWord.Document doc,
            string findToken,
            string newFont,
            bool includeAllStories)
        {
            if (doc == null || string.IsNullOrEmpty(findToken) || string.IsNullOrWhiteSpace(newFont)) return;

            if (!includeAllStories)
            {
                ReplaceAsciiInRange(doc.Content, findToken, newFont);
                return;
            }

            foreach (MSWord.Range story in doc.StoryRanges)
            {
                MSWord.Range current = story;
                while (current != null)
                {
                    ReplaceAsciiInRange(current, findToken, newFont);
                    current = current.NextStoryRange;
                }
            }

            try
            {
                foreach (MSWord.Shape shape in doc.Shapes)
                {
                    if (shape.TextFrame != null && shape.TextFrame.HasText != 0)
                    {
                        ReplaceAsciiInRange(shape.TextFrame.TextRange, findToken, newFont);
                    }
                }
            }
            catch
            {
                // 跳过不可访问图形文本
            }
        }

        private static void ReplaceAsciiInRange(MSWord.Range range, string findToken, string newFont)
        {
            MSWord.Find find = range.Duplicate.Find;
            find.ClearFormatting();
            find.Replacement.ClearFormatting();
            find.Text = findToken;
            find.Replacement.Text = "^&";
            find.Forward = true;
            find.Wrap = MSWord.WdFindWrap.wdFindStop;
            find.Format = true;
            find.MatchByte = true;
            find.MatchCase = false;
            find.MatchWholeWord = false;
            find.MatchWildcards = false;
            find.Replacement.Font.NameAscii = newFont;
            find.Replacement.Font.NameOther = newFont;
            find.Execute(Replace: MSWord.WdReplace.wdReplaceAll);
            find.ClearFormatting();
            find.Replacement.ClearFormatting();
        }
    }
}
