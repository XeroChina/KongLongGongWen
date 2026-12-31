using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text.RegularExpressions;
using MSWord = Microsoft.Office.Interop.Word;

namespace 公文排版.Services
{
    /// <summary>单条标题序号更新指令。</summary>
    public class RenumberEdit
    {
        public int ParagraphIndex { get; set; }
        public int OldPrefixLength { get; set; }
        public string NewPrefix { get; set; }
        public int Level { get; set; }

        public RenumberEdit()
        {
        }

        public RenumberEdit(int paragraphIndex, int oldPrefixLength, string newPrefix, int level)
        {
            ParagraphIndex = paragraphIndex;
            OldPrefixLength = oldPrefixLength;
            NewPrefix = newPrefix;
            Level = level;
        }
    }

    /// <summary>
    /// Task B2：纯文本序号智能顺号（1~4 级，跳号/重号自动纠正，不限条数，三级严格半角 '.'）。
    /// </summary>
    public static class NumberingService
    {
        private static readonly Regex AttachmentStartRegex = new Regex(
            @"^附件\s*[0-9０-９一二三四五六七八九十]*\s*[：:]", RegexOptions.Compiled);

        private static readonly Regex AttachmentItemRegex = new Regex(
            @"^(?:\d+\s*[.．、]|[（(]\d+[）)]|[（(][一二三四五六七八九十]+[）)])", RegexOptions.Compiled);

        /// <summary>纯 C# 算法核心：计算每个段落需要更新的序号前缀。</summary>
        public static List<RenumberEdit> ComputeRenumberEdits(IList<string> paragraphTexts)
        {
            List<RenumberEdit> edits = new List<RenumberEdit>();
            if (paragraphTexts == null) return edits;

            int[] counters = new int[5];
            bool inAttachmentList = false;

            for (int i = 0; i < paragraphTexts.Count; i++)
            {
                string raw = paragraphTexts[i] ?? string.Empty;
                string rawLine = raw.Replace("\r", string.Empty).Replace("\n", string.Empty);
                string text = rawLine.Replace("\v", string.Empty).Replace("\u000b", string.Empty)
                    .Trim(' ', '\u3000', '\t', '\u00a0');

                if (text.Length == 0) continue;

                if (AttachmentStartRegex.IsMatch(text))
                {
                    inAttachmentList = true;
                    continue;
                }

                if (inAttachmentList)
                {
                    if (AttachmentItemRegex.IsMatch(text))
                    {
                        // 附件列表内的编号条目：跳过，不误判为三级标题
                        continue;
                    }
                    inAttachmentList = false;
                }

                int level = TitleNumberingHelper.DetectHeadingLevel(text);
                if (level < 1 || level > 4) continue;

                counters[level]++;
                for (int d = level + 1; d <= 4; d++)
                {
                    counters[d] = 0;
                }

                string newPrefix = TitleNumberingHelper.FormatPrefix(level, counters[level]);
                int oldLength = TitleNumberingHelper.GetExistingPrefixLength(rawLine);
                string oldPrefix = oldLength > 0 ? rawLine.Substring(0, oldLength) : string.Empty;

                if (!string.Equals(oldPrefix, newPrefix, StringComparison.Ordinal))
                {
                    edits.Add(new RenumberEdit(i, oldLength, newPrefix, level));
                }
            }

            return edits;
        }

        /// <summary>在 Word 中对选区或全文执行纯文本序号顺号，仅替换前缀子范围以保护段内标题混合格式。</summary>
        public static int RenumberDocumentOrSelection(MSWord.Application app, bool selectionOnly)
        {
            int updated = 0;
            if (app == null) return 0;
            if (app.Documents.Count == 0) return 0;

            WordTransaction.Run(app, "纯文本序号智能顺号", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                MSWord.Range scope = selectionOnly ? app.Selection.Range : doc.Content;

                List<MSWord.Paragraph> paragraphs = new List<MSWord.Paragraph>();
                List<string> texts = new List<string>();

                try
                {
                    foreach (MSWord.Paragraph p in scope.Paragraphs)
                    {
                        if (p == null) continue;
                        if (IsInTable(p)) continue;
                        if (IsAutoNumbered(p)) continue;
                        paragraphs.Add(p);
                        texts.Add(GetParagraphText(p));
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("NumberingService.RenumberDocumentOrSelection collect: " + ex.Message);
                }

                List<RenumberEdit> edits = ComputeRenumberEdits(texts);
                for (int i = 0; i < edits.Count; i++)
                {
                    RenumberEdit edit = edits[i];
                    if (edit == null) continue;
                    if (edit.ParagraphIndex < 0 || edit.ParagraphIndex >= paragraphs.Count) continue;

                    try
                    {
                        MSWord.Paragraph para = paragraphs[edit.ParagraphIndex];
                        MSWord.Range content = para.Range.Duplicate;
                        if (content.End > content.Start)
                        {
                            content.MoveEnd(MSWord.WdUnits.wdCharacter, -1);
                        }

                        int start = content.Start;
                        int prefixLen = edit.OldPrefixLength;
                        if (prefixLen > content.End - start) prefixLen = content.End - start;
                        if (prefixLen < 0) prefixLen = 0;

                        // 仅定位前缀子范围替换，严禁覆盖整段 para.Range.Text，保留段内标题前半加粗/后半正文混合格式
                        MSWord.Range prefixRange = doc.Range(start, start + prefixLen);
                        prefixRange.Text = edit.NewPrefix;

                        try
                        {
                            para.Format.OutlineLevel = GetOutlineLevel(edit.Level);
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("NumberingService.RenumberDocumentOrSelection outline: " + ex.Message);
                        }

                        updated++;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("NumberingService.RenumberDocumentOrSelection edit: " + ex.Message);
                    }
                }

                if (updated == 0)
                {
                    app.StatusBar = "序号已连续规范，无需调整";
                }
                else
                {
                    app.StatusBar = "已顺号更新 " + updated + " 条标题序号";
                }
            });

            return updated;
        }

        private static bool IsInTable(MSWord.Paragraph p)
        {
            try
            {
                return Convert.ToInt32(p.Range.Information[MSWord.WdInformation.wdWithInTable]) != 0;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("NumberingService.IsInTable: " + ex.Message);
                return false;
            }
        }

        private static bool IsAutoNumbered(MSWord.Paragraph p)
        {
            try
            {
                return p.Range.ListFormat.ListType != MSWord.WdListType.wdListNoNumbering;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("NumberingService.IsAutoNumbered: " + ex.Message);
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
                Debug.WriteLine("NumberingService.GetParagraphText: " + ex.Message);
                return string.Empty;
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
    }
}
