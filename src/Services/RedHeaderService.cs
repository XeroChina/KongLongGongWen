using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using MSWord = Microsoft.Office.Interop.Word;
using MSOffice = Microsoft.Office.Core;
using 公文排版.Models;

namespace 公文排版.Services
{
    /// <summary>公文函线类型（7 种国标变体）。</summary>
    public enum RedLineType
    {
        /// <summary>普通红线 2.25pt</summary>
        Standard,
        /// <summary>五角星函线（线中居中五角星）</summary>
        Star,
        /// <summary>党发函线：粗细双线或居中五角星红线</summary>
        Party,
        /// <summary>等宽红线 156mm</summary>
        EqualWidth,
        /// <summary>上文武线：上粗下细</summary>
        TopThickBottomThin,
        /// <summary>下文武线：上细下粗</summary>
        TopThinBottomThick,
        /// <summary>下沿函线</summary>
        BottomEdge
    }

    /// <summary>红头配置（版头向导参数）。</summary>
    public class RedHeaderConfig
    {
        /// <summary>下行文 / 上行文 / 平行文 / 便函</summary>
        public string DocType { get; set; }
        /// <summary>份号，6 位数字如 000001</summary>
        public string CopyNumber { get; set; }
        /// <summary>密级：无 / 秘密 / 机密 / 绝密</summary>
        public string SecretLevel { get; set; }
        /// <summary>保密期限如 10年</summary>
        public string SecretTerm { get; set; }
        /// <summary>紧急程度：无 / 特急 / 加急</summary>
        public string Urgency { get; set; }
        /// <summary>发文机关第一行</summary>
        public string OrgName { get; set; }
        /// <summary>发文机关第二行（联合/双行）</summary>
        public string OrgNameLine2 { get; set; }
        /// <summary>发文字号原始输入（将规范化为六角括号）</summary>
        public string DocCode { get; set; }
        /// <summary>签发人（上行文用）</summary>
        public string Signer { get; set; }
        /// <summary>红头字体，默认方正小标宋简体</summary>
        public string HeaderFont { get; set; }
        /// <summary>红头字号 pt，默认 36</summary>
        public float HeaderSizePt { get; set; }
        /// <summary>函线类型</summary>
        public RedLineType LineType { get; set; }

        public RedHeaderConfig()
        {
            DocType = "下行文";
            CopyNumber = string.Empty;
            SecretLevel = "无";
            SecretTerm = string.Empty;
            Urgency = "无";
            OrgName = string.Empty;
            OrgNameLine2 = string.Empty;
            DocCode = string.Empty;
            Signer = string.Empty;
            HeaderFont = "方正小标宋简体";
            HeaderSizePt = 36f;
            LineType = RedLineType.Standard;
        }
    }

    /// <summary>
    /// Task C1：可视化红头向导、7 种公文函线与国标附件说明生成器。
    /// </summary>
    public static class RedHeaderService
    {
        private const string LineShapePrefix = "KL_RedLine_";

        private static readonly Regex YearBracketRegex = new Regex(
            @"[\[【（(]\s*(\d{4})\s*[\]】）)]", RegexOptions.Compiled);

        private static readonly Regex SequenceRegex = new Regex(
            @"^(\D*?)〔(\d{4})〕\s*(?:第\s*)?0*(\d+)\s*号\s*$", RegexOptions.Compiled);

        /// <summary>
        /// 规范发文字号：将 [2026]、【2026】、(2026)、（2026） 统一为六角括号 〔2026〕，
        /// 并去除序号前导虚位零（〔2026〕01号 → 〔2026〕1号）。
        /// </summary>
        public static string NormalizeDocCode(string rawCode)
        {
            if (string.IsNullOrWhiteSpace(rawCode)) return string.Empty;
            string code = rawCode.Trim();

            // 1. 各种括号统一为六角括号
            code = YearBracketRegex.Replace(code, "〔$1〕");

            // 2. 去除“第”字与序号前导虚位零：〔2026〕005号 / 〔2026〕第5号 → 〔2026〕5号
            Match m = SequenceRegex.Match(code);
            if (m.Success)
            {
                string prefix = m.Groups[1].Value;
                string year = m.Groups[2].Value;
                string seq = m.Groups[3].Value;
                code = prefix + "〔" + year + "〕" + seq + "号";
            }

            return code;
        }

        /// <summary>
        /// 按 GB/T 9704—2012 §7.3.4 生成国标附件说明：
        /// 单附件无序号末尾无标点；多附件每条自动去除末尾句号/分号/逗号。
        /// </summary>
        public static string FormatAttachmentLines(IList<string> items)
        {
            if (items == null || items.Count == 0) return string.Empty;

            List<string> cleaned = new List<string>();
            for (int i = 0; i < items.Count; i++)
            {
                string item = items[i];
                if (string.IsNullOrWhiteSpace(item)) continue;
                string s = item.Trim();
                // 去除末尾标点
                while (s.Length > 0 && (s.EndsWith("。") || s.EndsWith("；") || s.EndsWith(";") ||
                       s.EndsWith("，") || s.EndsWith(",") || s.EndsWith("、") || s.EndsWith(".")))
                {
                    s = s.Substring(0, s.Length - 1).TrimEnd();
                }
                if (s.Length > 0) cleaned.Add(s);
            }

            if (cleaned.Count == 0) return string.Empty;
            if (cleaned.Count == 1)
            {
                return "附件：" + cleaned[0];
            }

            StringBuilder sb = new StringBuilder();
            sb.Append("附件：1. " + cleaned[0]);
            for (int i = 1; i < cleaned.Count; i++)
            {
                sb.Append("\r\n");
                sb.Append((i + 1).ToString() + ". " + cleaned[i]);
            }
            return sb.ToString();
        }

        /// <summary>
        /// 在文档首部插入标准版头（份号、密级★期限、紧急程度、红色发文机关标志、发文字号/签发人、函线）。
        /// </summary>
        public static void InsertRedHeader(MSWord.Application app, RedHeaderConfig config, FormatPreset preset)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;
            if (config == null) config = new RedHeaderConfig();
            if (preset == null) preset = FormatPreset.CreateAgencyPracticeDefault();
            preset.EnsureDefaults();

            WordTransaction.Run(app, "插入红头版头", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                MSWord.WdColor red = MSWord.WdColor.wdColorRed;
                MSWord.WdParagraphAlignment center = MSWord.WdParagraphAlignment.wdAlignParagraphCenter;
                MSWord.WdParagraphAlignment left = MSWord.WdParagraphAlignment.wdAlignParagraphLeft;

                float size3 = 16f; // 3 号字
                float sizeHeader = config.HeaderSizePt > 0f ? config.HeaderSizePt : 36f;
                string headerFont = string.IsNullOrWhiteSpace(config.HeaderFont) ? "方正小标宋简体" : config.HeaderFont;
                string latin = !string.IsNullOrWhiteSpace(preset.LatinFontName) ? preset.LatinFontName : "Times New Roman";

                int cursor = 0;

                // ① 份号（顶格，3 号黑体）
                if (!string.IsNullOrWhiteSpace(config.CopyNumber))
                {
                    AppendHeaderParagraph(doc, ref cursor, config.CopyNumber.Trim(), "黑体", size3,
                        MSWord.WdColor.wdColorAutomatic, left, 0f, latin);
                }

                // ② 密级★期限（3 号黑体）
                bool hasSecret = !string.IsNullOrWhiteSpace(config.SecretLevel) && config.SecretLevel != "无";
                if (hasSecret)
                {
                    string secretLine = config.SecretLevel;
                    if (!string.IsNullOrWhiteSpace(config.SecretTerm))
                    {
                        secretLine += "★" + config.SecretTerm.Trim();
                    }
                    AppendHeaderParagraph(doc, ref cursor, secretLine, "黑体", size3,
                        MSWord.WdColor.wdColorAutomatic, left, 0f, latin);
                }

                // ③ 紧急程度（3 号黑体）
                bool hasUrgency = !string.IsNullOrWhiteSpace(config.Urgency) && config.Urgency != "无";
                if (hasUrgency)
                {
                    AppendHeaderParagraph(doc, ref cursor, config.Urgency.Trim(), "黑体", size3,
                        MSWord.WdColor.wdColorAutomatic, left, 0f, latin);
                }

                // ④ 发文机关第一行（红色居中）
                if (!string.IsNullOrWhiteSpace(config.OrgName))
                {
                    AppendHeaderParagraph(doc, ref cursor, config.OrgName.Trim(), headerFont, sizeHeader,
                        red, center, 0f, latin);
                }

                // ⑤ 发文机关第二行（如有，红色居中）
                if (!string.IsNullOrWhiteSpace(config.OrgNameLine2))
                {
                    AppendHeaderParagraph(doc, ref cursor, config.OrgNameLine2.Trim(), headerFont, sizeHeader,
                        red, center, 0f, latin);
                }

                // ⑥ 发文字号（规范化）+ 签发人（上行文）
                string normCode = NormalizeDocCode(config.DocCode);
                bool isUpward = string.Equals(config.DocType, "上行文", StringComparison.Ordinal);
                if (!string.IsNullOrWhiteSpace(normCode) || isUpward)
                {
                    if (isUpward)
                    {
                        string codePart = string.IsNullOrWhiteSpace(normCode) ? string.Empty : normCode;
                        string signerLabel = "签发人：";
                        string signerName = string.IsNullOrWhiteSpace(config.Signer) ? string.Empty : config.Signer.Trim();
                        string line = codePart;
                        if (line.Length > 0) line += "    ";
                        line += signerLabel + signerName;

                        int lineStart = cursor;
                        AppendHeaderParagraph(doc, ref cursor, line, "仿宋", size3,
                            MSWord.WdColor.wdColorAutomatic, left, 1f, latin);

                        // 签发人姓名单独套用 3 号楷体
                        if (signerName.Length > 0)
                        {
                            int signerStart = lineStart + line.Length - signerName.Length;
                            try
                            {
                                MSWord.Range signerRange = doc.Range(signerStart, signerStart + signerName.Length);
                                ApplyFont(signerRange, "楷体", size3, false, false, latin);
                            }
                            catch (Exception ex)
                            {
                                Debug.WriteLine("RedHeaderService.InsertRedHeader signer font: " + ex.Message);
                            }
                        }
                    }
                    else if (!string.IsNullOrWhiteSpace(normCode))
                    {
                        AppendHeaderParagraph(doc, ref cursor, normCode, "仿宋", size3,
                            MSWord.WdColor.wdColorAutomatic, center, 0f, latin);
                    }
                }

                // 函线锚点：紧贴发文字号下方
                try
                {
                    MSWord.Range anchorRange = doc.Range(cursor, cursor);
                    InsertRedLineAtRange(app, doc, anchorRange, config.LineType);
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("RedHeaderService.InsertRedHeader line: " + ex.Message);
                }

                app.StatusBar = "红头版头已插入（" + config.DocType + "）";
            });
        }

        /// <summary>
        /// 内部辅助：在游标位置追加一个版头段落并套用字体/颜色/对齐/缩进，游标自动前移。
        /// </summary>
        private static void AppendHeaderParagraph(MSWord.Document doc, ref int cursor, string text,
            string fontName, float sizePt, MSWord.WdColor color, MSWord.WdParagraphAlignment align,
            float leftIndentChars, string latin)
        {
            if (doc == null || string.IsNullOrEmpty(text)) return;
            int start = cursor;
            try
            {
                MSWord.Range insert = doc.Range(cursor, cursor);
                insert.InsertBefore(text + "\r");
            }
            catch (Exception ex)
            {
                Debug.WriteLine("RedHeaderService.AppendHeaderParagraph insert: " + ex.Message);
                return;
            }

            try
            {
                MSWord.Range r = doc.Range(start, start + text.Length);
                ApplyFont(r, fontName, sizePt, false, false, latin);
                if (color != MSWord.WdColor.wdColorAutomatic)
                {
                    r.Font.Color = color;
                }
                r.ParagraphFormat.Alignment = align;
                r.ParagraphFormat.CharacterUnitLeftIndent = leftIndentChars;
                r.ParagraphFormat.CharacterUnitRightIndent = 0f;
                r.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("RedHeaderService.AppendHeaderParagraph format: " + ex.Message);
            }

            cursor = start + text.Length + 1;
        }

        /// <summary>
        /// 插入一种红色公文函线（宽度对齐当前节版心宽度），Shape 命名带 KL_RedLine_ 前缀。
        /// </summary>
        public static void InsertRedLine(MSWord.Application app, RedLineType lineType)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            WordTransaction.Run(app, "插入公文函线", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                MSWord.Range anchorRange = app.Selection.Range;
                InsertRedLineAtRange(app, doc, anchorRange, lineType);
            });
        }

        /// <summary>
        /// 内部辅助：在指定锚点范围插入函线（不开启嵌套事务）。
        /// </summary>
        private static void InsertRedLineAtRange(MSWord.Application app, MSWord.Document doc,
            MSWord.Range anchorRange, RedLineType lineType)
        {
            if (doc == null) return;

            float usableWidth = GetUsableWidth(app, doc);
            if (usableWidth <= 0f) usableWidth = app.MillimetersToPoints(156f);

            // 在锚点处插入一个空段落作为函线载体（段落边框更稳定且便于清除）
            MSWord.Paragraph anchorPara = null;
            try
            {
                MSWord.Range anchor = anchorRange != null ? anchorRange.Duplicate : doc.Range(0, 0);
                anchor.Collapse(MSWord.WdCollapseDirection.wdCollapseStart);
                anchor.InsertParagraphAfter();
                anchorPara = anchor.Paragraphs[1];
            }
            catch (Exception ex)
            {
                Debug.WriteLine("RedHeaderService.InsertRedLineAtRange anchor: " + ex.Message);
            }

            switch (lineType)
            {
                case RedLineType.Standard:
                    SetParagraphBorder(anchorPara, MSWord.WdBorderType.wdBorderBottom,
                        MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth225pt);
                    break;

                case RedLineType.Star:
                    SetParagraphBorder(anchorPara, MSWord.WdBorderType.wdBorderBottom,
                        MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth225pt);
                    try
                    {
                        MSWord.Range starRange = anchorPara.Range.Duplicate;
                        starRange.Collapse(MSWord.WdCollapseDirection.wdCollapseStart);
                        starRange.InsertBefore("★\r");
                        MSWord.Range starDoc = doc.Range(starRange.Start, starRange.Start + 1);
                        ApplyFont(starDoc, "黑体", 14f, false, false, "Times New Roman");
                        starDoc.Font.Color = MSWord.WdColor.wdColorRed;
                        starDoc.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphCenter;
                        starDoc.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("RedHeaderService.InsertRedLineAtRange star: " + ex.Message);
                    }
                    break;

                case RedLineType.Party:
                    SetParagraphBorder(anchorPara, MSWord.WdBorderType.wdBorderTop,
                        MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth225pt);
                    SetParagraphBorder(anchorPara, MSWord.WdBorderType.wdBorderBottom,
                        MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth075pt);
                    break;

                case RedLineType.EqualWidth:
                    InsertLineShape(app, doc, usableWidth, 2.25f, "equal");
                    break;

                case RedLineType.TopThickBottomThin:
                    SetParagraphBorder(anchorPara, MSWord.WdBorderType.wdBorderTop,
                        MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth225pt);
                    SetParagraphBorder(anchorPara, MSWord.WdBorderType.wdBorderBottom,
                        MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth075pt);
                    break;

                case RedLineType.TopThinBottomThick:
                    SetParagraphBorder(anchorPara, MSWord.WdBorderType.wdBorderTop,
                        MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth075pt);
                    SetParagraphBorder(anchorPara, MSWord.WdBorderType.wdBorderBottom,
                        MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth225pt);
                    break;

                case RedLineType.BottomEdge:
                    SetParagraphBorder(anchorPara, MSWord.WdBorderType.wdBorderBottom,
                        MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth225pt);
                    break;
            }

            app.StatusBar = "已插入 " + LineTypeName(lineType) + "（宽度 " + Math.Round(usableWidth, 1) + "pt）";
        }

        /// <summary>
        /// 倒序删除文档内 KL_RedLine_ 命名的 Shape，并清除红色段落边框。
        /// </summary>
        public static void ClearRedLines(MSWord.Application app)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            WordTransaction.Run(app, "清除公文函线", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                int count = 0;

                // 1. 倒序删除 Shape 函线
                try
                {
                    int shapeCount = doc.Shapes.Count;
                    for (int i = shapeCount; i >= 1; i--)
                    {
                        try
                        {
                            MSWord.Shape shape = doc.Shapes[i];
                            if (shape.Name != null && shape.Name.StartsWith(LineShapePrefix))
                            {
                                shape.Delete();
                                count++;
                            }
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("RedHeaderService.ClearRedLines shapes: " + ex.Message);
                        }
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("RedHeaderService.ClearRedLines shape count: " + ex.Message);
                }

                // 2. 清除全文档段落的红色上下边框（仅清除颜色为红色的边框，避免误伤普通黑边框）
                try
                {
                    foreach (MSWord.Paragraph para in doc.Paragraphs)
                    {
                        if (para == null) continue;
                        try
                        {
                            ClearBorderIfRed(para, MSWord.WdBorderType.wdBorderTop);
                            ClearBorderIfRed(para, MSWord.WdBorderType.wdBorderBottom);
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("RedHeaderService.ClearRedLines para: " + ex.Message);
                        }
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("RedHeaderService.ClearRedLines paragraphs: " + ex.Message);
                }

                app.StatusBar = "已清除 " + count + " 个函线 Shape 及红色段落边框";
            });
        }

        /// <summary>
        /// 在光标处插入国标附件说明（上方空一行、3 号仿宋、左空二字、多附件悬挂缩进、末尾无标点）。
        /// </summary>
        public static void InsertAttachmentNote(MSWord.Application app, IList<string> items, FormatPreset preset)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;
            if (items == null || items.Count == 0) return;
            if (preset == null) preset = FormatPreset.CreateAgencyPracticeDefault();
            preset.EnsureDefaults();

            string note = FormatAttachmentLines(items);
            if (string.IsNullOrEmpty(note)) return;

            WordTransaction.Run(app, "插入附件说明", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                string latin = !string.IsNullOrWhiteSpace(preset.LatinFontName) ? preset.LatinFontName : "Times New Roman";

                MSWord.Range insertRange = app.Selection.Range.Duplicate;
                insertRange.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);

                // 在光标位置插入一个空段落（正文下空一行）
                insertRange.InsertAfter("\r");
                insertRange.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);

                string[] lines = note.Split(new string[] { "\r\n", "\n" }, StringSplitOptions.None);
                for (int i = 0; i < lines.Length; i++)
                {
                    string lineText = lines[i];
                    if (string.IsNullOrWhiteSpace(lineText)) continue;

                    int lineStart = insertRange.Start;
                    insertRange.InsertAfter(lineText + "\r");
                    insertRange.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);

                    MSWord.Range lineRange = doc.Range(lineStart, lineStart + lineText.Length);
                    ApplyFont(lineRange, "仿宋", 16f, false, false, latin);
                    lineRange.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphLeft;
                    lineRange.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                    lineRange.ParagraphFormat.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceExactly;
                    lineRange.ParagraphFormat.LineSpacing = 28f;
                    // 第 1 行「附件：...」左空 2 字；多附件后续条目左空 5 字与「1. 」对齐
                    lineRange.ParagraphFormat.CharacterUnitLeftIndent = (i == 0) ? 2f : 5f;
                }

                app.StatusBar = "已插入附件说明（" + items.Count + " 项）";
            });
        }

        #region 内部辅助

        private static float GetUsableWidth(MSWord.Application app, MSWord.Document doc)
        {
            try
            {
                MSWord.PageSetup ps = doc.Sections[1].PageSetup;
                return ps.PageWidth - ps.LeftMargin - ps.RightMargin;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("RedHeaderService.GetUsableWidth: " + ex.Message);
                return 0f;
            }
        }

        private static void ApplyFont(MSWord.Range range, string farEastName, float sizePt, bool bold, bool italic, string latinName)
        {
            if (range == null) return;
            try
            {
                range.Font.NameFarEast = farEastName;
                range.Font.NameAscii = latinName;
                range.Font.NameOther = latinName;
                range.Font.Size = sizePt;
                range.Font.Bold = bold ? 1 : 0;
                range.Font.Italic = italic ? 1 : 0;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("RedHeaderService.ApplyFont: " + ex.Message);
            }
        }

        private static void SetParagraphBorder(MSWord.Paragraph para, MSWord.WdBorderType borderType,
            MSWord.WdLineStyle style, MSWord.WdLineWidth width)
        {
            if (para == null) return;
            try
            {
                MSWord.Border border = para.Borders[borderType];
                border.LineStyle = style;
                border.LineWidth = width;
                border.Color = MSWord.WdColor.wdColorRed;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("RedHeaderService.SetParagraphBorder: " + ex.Message);
            }
        }

        private static void ClearBorderIfRed(MSWord.Paragraph para, MSWord.WdBorderType borderType)
        {
            try
            {
                MSWord.Border border = para.Borders[borderType];
                if (border.LineStyle != MSWord.WdLineStyle.wdLineStyleNone)
                {
                    try
                    {
                        if (border.Color == MSWord.WdColor.wdColorRed)
                        {
                            border.LineStyle = MSWord.WdLineStyle.wdLineStyleNone;
                        }
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("RedHeaderService.ClearBorderIfRed color: " + ex.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("RedHeaderService.ClearBorderIfRed: " + ex.Message);
            }
        }

        private static void InsertLineShape(MSWord.Application app, MSWord.Document doc, float widthPt, float thicknessPt, string tag)
        {
            try
            {
                MSWord.Shape line = doc.Shapes.AddLine(0f, 0f, widthPt, 0f);
                line.Name = LineShapePrefix + tag;
                line.Line.ForeColor.RGB = 255; // RGB(255,0,0)
                line.Line.Weight = thicknessPt;
                line.WrapFormat.Type = MSWord.WdWrapType.wdWrapTopBottom;
                line.Left = 0f;
                line.Top = 0f;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("RedHeaderService.InsertLineShape: " + ex.Message);
            }
        }

        private static string LineTypeName(RedLineType t)
        {
            switch (t)
            {
                case RedLineType.Standard: return "普通红线";
                case RedLineType.Star: return "五角星函线";
                case RedLineType.Party: return "党发函线";
                case RedLineType.EqualWidth: return "等宽函线";
                case RedLineType.TopThickBottomThin: return "上文武线";
                case RedLineType.TopThinBottomThick: return "下文武线";
                case RedLineType.BottomEdge: return "下沿函线";
                default: return "公文函线";
            }
        }

        #endregion
    }
}
