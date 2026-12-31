using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using MSOffice = Microsoft.Office.Core;
using 公文排版.Models;

namespace 公文排版.Services
{
    /// <summary>
    /// 公文派风格高频快捷工具业务逻辑：页面版面、副标题/缩进/行距/清除格式、扩展清理与快捷打印。
    /// 所有修改文档的方法均在内部通过 WordTransaction.Run 包裹，确保一步 Ctrl+Z 完整撤销。
    /// </summary>
    public static class QuickToolsService
    {
        #region (1) 快捷页面与版面

        public static void ApplyOfficialMargins(MSWord.Application app)
        {
            ApplyMargins(app, "公文边距", 37f, 35f, 28f, 26f, 24.7f, true);
        }

        public static void ApplyLetterMargins(MSWord.Application app)
        {
            ApplyMargins(app, "信函边距", 27f, 20f, 28f, 26f, 0f, true);
        }

        public static void ApplyDefaultMargins(MSWord.Application app)
        {
            ApplyMargins(app, "默认边距", 25.4f, 25.4f, 31.8f, 31.8f, 0f, false);
        }

        private static void ApplyMargins(MSWord.Application app, string undoName, float topMm, float bottomMm, float leftMm, float rightMm, float footerMm, bool setA4)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            WordTransaction.Run(app, undoName, delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                MSWord.Selection selection = app.Selection;

                if (doc.Sections.Count <= 1)
                {
                    ApplyPageSetup(app, doc.PageSetup, topMm, bottomMm, leftMm, rightMm, footerMm, setA4);
                }
                else
                {
                    MSWord.Sections selectionSections = selection.Range.Sections;
                    int startSection = 1;
                    int endSection = doc.Sections.Count;
                    try
                    {
                        startSection = selectionSections[1].Index;
                        endSection = selectionSections[selectionSections.Count].Index;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("QuickToolsService.ApplyMargins sections: " + ex.Message);
                        startSection = 1;
                        endSection = doc.Sections.Count;
                    }
                    if (startSection < 1) startSection = 1;
                    if (endSection < startSection) endSection = startSection;
                    if (endSection > doc.Sections.Count) endSection = doc.Sections.Count;
                    for (int i = startSection; i <= endSection; i++)
                    {
                        ApplyPageSetup(app, doc.Sections[i].PageSetup, topMm, bottomMm, leftMm, rightMm, footerMm, setA4);
                    }
                }

                app.StatusBar = "已应用" + undoName + "（上" + topMm + "mm / 下" + bottomMm + "mm / 左" + leftMm + "mm / 右" + rightMm + "mm）";
            });
        }

        private static void ApplyPageSetup(MSWord.Application app, MSWord.PageSetup pageSetup, float topMm, float bottomMm, float leftMm, float rightMm, float footerMm, bool setA4)
        {
            if (setA4)
            {
                pageSetup.PaperSize = MSWord.WdPaperSize.wdPaperA4;
            }
            pageSetup.TopMargin = app.MillimetersToPoints(topMm);
            pageSetup.BottomMargin = app.MillimetersToPoints(bottomMm);
            pageSetup.LeftMargin = app.MillimetersToPoints(leftMm);
            pageSetup.RightMargin = app.MillimetersToPoints(rightMm);
            if (footerMm > 0f)
            {
                pageSetup.FooterDistance = app.MillimetersToPoints(footerMm);
            }
        }

        public static void TogglePageOrientation(MSWord.Application app)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            WordTransaction.Run(app, "横纵向切换", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                MSWord.PageSetup pageSetup = app.Selection.Range.Sections[1].PageSetup;
                if (pageSetup.Orientation == MSWord.WdOrientation.wdOrientPortrait)
                {
                    pageSetup.Orientation = MSWord.WdOrientation.wdOrientLandscape;
                    app.StatusBar = "当前节已切换为横向";
                }
                else
                {
                    pageSetup.Orientation = MSWord.WdOrientation.wdOrientPortrait;
                    app.StatusBar = "当前节已切换为纵向";
                }
            });
        }

        public static void InsertPortraitPage(MSWord.Application app)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            WordTransaction.Run(app, "插入竖页", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                MSWord.Selection selection = app.Selection;
                try
                {
                    app.ActiveWindow.ActivePane.View.SeekView = MSWord.WdSeekView.wdSeekMainDocument;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("QuickToolsService.InsertPortraitPage seek: " + ex.Message);
                }

                MSWord.WdOrientation originalOrientation = selection.Range.Sections[1].PageSetup.Orientation;
                bool atDocumentEnd = selection.Range.End >= doc.Content.End - 1;

                selection.InsertBreak(MSWord.WdBreakType.wdSectionBreakNextPage);
                selection.PageSetup.Orientation = MSWord.WdOrientation.wdOrientPortrait;

                if (!atDocumentEnd)
                {
                    selection.InsertBreak(MSWord.WdBreakType.wdSectionBreakNextPage);
                    selection.PageSetup.Orientation = originalOrientation;
                }

                app.StatusBar = "已插入纵向页面";
            });
        }

        public static void RemoveBindingLine(MSWord.Application app)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            WordTransaction.Run(app, "删除装订线", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                int removed = 0;

                removed += RemoveBindingLineShapes(doc.Shapes);

                MSWord.WdHeaderFooterIndex[] indexes = new MSWord.WdHeaderFooterIndex[]
                {
                    MSWord.WdHeaderFooterIndex.wdHeaderFooterPrimary,
                    MSWord.WdHeaderFooterIndex.wdHeaderFooterFirstPage,
                    MSWord.WdHeaderFooterIndex.wdHeaderFooterEvenPages
                };

                for (int s = 1; s <= doc.Sections.Count; s++)
                {
                    MSWord.Section section = doc.Sections[s];
                    for (int k = 0; k < indexes.Length; k++)
                    {
                        try
                        {
                            MSWord.HeaderFooter header = section.Headers[indexes[k]];
                            if (header != null)
                            {
                                removed += RemoveBindingLineShapes(header.Shapes);
                            }
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("QuickToolsService.RemoveBindingLine header: " + ex.Message);
                        }

                        try
                        {
                            MSWord.HeaderFooter footer = section.Footers[indexes[k]];
                            if (footer != null)
                            {
                                removed += RemoveBindingLineShapes(footer.Shapes);
                            }
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("QuickToolsService.RemoveBindingLine footer: " + ex.Message);
                        }
                    }
                }

                app.StatusBar = removed > 0 ? ("已删除 " + removed + " 个装订线对象") : "未找到插件插入的装订线对象";
            });
        }

        private static int RemoveBindingLineShapes(MSWord.Shapes shapes)
        {
            if (shapes == null) return 0;
            int removed = 0;
            int count = 0;
            try
            {
                count = shapes.Count;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("QuickToolsService.RemoveBindingLineShapes count: " + ex.Message);
                return 0;
            }

            for (int i = count; i >= 1; i--)
            {
                try
                {
                    MSWord.Shape shape = shapes[i];
                    if (IsBindingLineShape(shape))
                    {
                        shape.Delete();
                        removed++;
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("QuickToolsService.RemoveBindingLineShapes item: " + ex.Message);
                }
            }
            return removed;
        }

        private static bool IsBindingLineShape(MSWord.Shape shape)
        {
            if (shape == null) return false;
            try
            {
                string name = shape.Name ?? string.Empty;
                if (name.IndexOf("BindLine", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    name.IndexOf("装订线", StringComparison.Ordinal) >= 0)
                {
                    return true;
                }

                bool hasText = false;
                try
                {
                    hasText = Convert.ToInt32(shape.TextFrame.HasText) != 0;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("QuickToolsService.IsBindingLineShape HasText: " + ex.Message);
                    hasText = false;
                }

                if (hasText)
                {
                    string text = shape.TextFrame.TextRange.Text ?? string.Empty;
                    string compact = text.Replace(" ", string.Empty)
                        .Replace("\u3000", string.Empty)
                        .Replace("\r", string.Empty)
                        .Replace("\n", string.Empty)
                        .Trim();
                    if (compact.IndexOf("装订线", StringComparison.Ordinal) >= 0)
                    {
                        return true;
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("QuickToolsService.IsBindingLineShape: " + ex.Message);
            }
            return false;
        }

        #endregion

        #region (2) 副标题、缩进、行距与清除格式

        public static void ApplySubTitle(MSWord.Application app, FormatPreset preset, Action<MSWord.Range, FontSpec, FormatPreset> applyFontSpecAction, bool alignRight = false)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;
            if (applyFontSpecAction == null) return;

            WordTransaction.Run(app, "公文副标题", delegate
            {
                MSWord.Range target = app.Selection.Range;
                MSWord.ParagraphFormat pf = target.ParagraphFormat;
                MSWord.WdParagraphAlignment currentAlignment = pf.Alignment;

                bool useRight;
                if (alignRight)
                {
                    useRight = true;
                }
                else
                {
                    // 默认居中；若当前已居中则切换为右对齐，再次点击切回居中
                    useRight = currentAlignment == MSWord.WdParagraphAlignment.wdAlignParagraphCenter;
                }

                FontSpec spec = (preset != null && preset.SubTitle != null)
                    ? preset.SubTitle
                    : new FontSpec("楷体", 16f, false, false);

                applyFontSpecAction(target, spec, preset);
                target.Font.Bold = 0;
                target.Font.Italic = 0;

                pf.CharacterUnitFirstLineIndent = 0;
                pf.FirstLineIndent = 0;
                pf.LeftIndent = 0;
                pf.CharacterUnitLeftIndent = 0;
                pf.RightIndent = 0;
                pf.CharacterUnitRightIndent = 0;
                pf.Alignment = useRight
                    ? MSWord.WdParagraphAlignment.wdAlignParagraphRight
                    : MSWord.WdParagraphAlignment.wdAlignParagraphCenter;

                app.StatusBar = "公文副标题：" + (useRight ? "右对齐" : "居中对齐") + "（" + spec.Name + " " + spec.SizePt + "pt）";
            });
        }

        public static void ApplyIndent(MSWord.Application app, float leftChars, float rightChars)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            string undoName = leftChars > 0f
                ? ("左空" + leftChars + "字")
                : ("右空" + rightChars + "字");

            WordTransaction.Run(app, undoName, delegate
            {
                MSWord.ParagraphFormat pf = app.Selection.ParagraphFormat;
                if (leftChars > 0f)
                {
                    pf.CharacterUnitFirstLineIndent = 0;
                    pf.FirstLineIndent = 0;
                    pf.LeftIndent = 0;
                    pf.CharacterUnitLeftIndent = leftChars;
                }
                if (rightChars > 0f)
                {
                    pf.RightIndent = 0;
                    pf.CharacterUnitRightIndent = rightChars;
                }
                app.StatusBar = "已设置" + undoName;
            });
        }

        public static void ApplyFixedLineSpacing(MSWord.Application app, float pt)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            WordTransaction.Run(app, "固定行距" + pt + "磅", delegate
            {
                MSWord.ParagraphFormat pf = app.Selection.ParagraphFormat;
                pf.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceExactly;
                pf.LineSpacing = pt;
                app.StatusBar = "已设置固定行距 " + pt + " 磅";
            });
        }

        public static void ApplyMultipleLineSpacing(MSWord.Application app, float lines)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            WordTransaction.Run(app, "设置" + lines + "倍行距", delegate
            {
                MSWord.ParagraphFormat pf = app.Selection.ParagraphFormat;
                if (lines <= 1.01f)
                {
                    pf.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceSingle;
                    app.StatusBar = "已设置单倍行距";
                }
                else if (Math.Abs(lines - 1.5f) < 0.01f)
                {
                    pf.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpace1pt5;
                    app.StatusBar = "已设置 1.5 倍行距";
                }
                else if (Math.Abs(lines - 2f) < 0.01f)
                {
                    pf.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceDouble;
                    app.StatusBar = "已设置 2 倍行距";
                }
                else
                {
                    pf.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceMultiple;
                    pf.LineSpacing = app.LinesToPoints(lines);
                    app.StatusBar = "已设置 " + lines + " 倍行距";
                }
            });
        }

        public static void ClearFormatting(MSWord.Application app)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            bool hasSelection = false;
            try
            {
                hasSelection = app.Selection.Characters.Count > 1;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("QuickToolsService.ClearFormatting selection: " + ex.Message);
            }

            MSWord.Range target;
            if (hasSelection)
            {
                target = app.Selection.Range;
            }
            else
            {
                DialogResult dr = MessageBox.Show("您未选中内容，是否清除当前段落格式？", "清除格式",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (dr != DialogResult.Yes) return;
                target = app.Selection.Paragraphs[1].Range;
            }

            WordTransaction.Run(app, "清除格式", delegate
            {
                target.Select();
                app.Selection.ClearFormatting();
                target.Font.Bold = 0;
                target.Font.Italic = 0;
                target.HighlightColorIndex = MSWord.WdColorIndex.wdNoHighlight;
                try
                {
                    target.Shading.BackgroundPatternColor = MSWord.WdColor.wdColorAutomatic;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("QuickToolsService.ClearFormatting shading: " + ex.Message);
                }

                MSWord.ParagraphFormat pf = target.ParagraphFormat;
                pf.CharacterUnitFirstLineIndent = 0;
                pf.FirstLineIndent = 0;
                pf.LeftIndent = 0;
                pf.CharacterUnitLeftIndent = 0;
                pf.RightIndent = 0;
                pf.CharacterUnitRightIndent = 0;

                app.StatusBar = "已清除所选内容格式";
            });
        }

        #endregion

        #region (3) 扩展清理工具

        public static int DeletePageBreaks(MSWord.Application app, bool selectionOnly)
        {
            int count = 0;
            if (app == null) return 0;
            if (app.Documents.Count == 0) return 0;

            WordTransaction.Run(app, "删除分页符", delegate
            {
                MSWord.Range target = GetScopeRange(app, selectionOnly);
                count = CountMatches(target, "^m");
                ReplaceAll(target, "^m", string.Empty);
                app.StatusBar = "已删除 " + count + " 个分页符";
            });
            return count;
        }

        public static int DeleteSectionBreaks(MSWord.Application app, bool selectionOnly)
        {
            int count = 0;
            if (app == null) return 0;
            if (app.Documents.Count == 0) return 0;

            WordTransaction.Run(app, "删除分节符", delegate
            {
                MSWord.Range target = GetScopeRange(app, selectionOnly);
                count = CountMatches(target, "^b");
                ReplaceAll(target, "^b", string.Empty);
                app.StatusBar = "已删除 " + count + " 个分节符";
            });
            return count;
        }

        public static int DeleteAllHeaders(MSWord.Application app)
        {
            int count = 0;
            if (app == null) return 0;
            if (app.Documents.Count == 0) return 0;

            WordTransaction.Run(app, "删除全部页眉", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                MSWord.WdHeaderFooterIndex[] indexes = new MSWord.WdHeaderFooterIndex[]
                {
                    MSWord.WdHeaderFooterIndex.wdHeaderFooterPrimary,
                    MSWord.WdHeaderFooterIndex.wdHeaderFooterFirstPage,
                    MSWord.WdHeaderFooterIndex.wdHeaderFooterEvenPages
                };

                for (int s = 1; s <= doc.Sections.Count; s++)
                {
                    MSWord.Section section = doc.Sections[s];
                    for (int k = 0; k < indexes.Length; k++)
                    {
                        try
                        {
                            MSWord.HeaderFooter header = section.Headers[indexes[k]];
                            if (header == null) continue;
                            ClearHeaderFooterRange(header);
                            count++;
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("QuickToolsService.DeleteAllHeaders: " + ex.Message);
                        }
                    }
                }

                app.StatusBar = "已清空 " + count + " 个页眉（含页眉横线）";
            });
            return count;
        }

        public static int DeleteAllFooters(MSWord.Application app)
        {
            int count = 0;
            if (app == null) return 0;
            if (app.Documents.Count == 0) return 0;

            WordTransaction.Run(app, "删除全部页脚", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                MSWord.WdHeaderFooterIndex[] indexes = new MSWord.WdHeaderFooterIndex[]
                {
                    MSWord.WdHeaderFooterIndex.wdHeaderFooterPrimary,
                    MSWord.WdHeaderFooterIndex.wdHeaderFooterFirstPage,
                    MSWord.WdHeaderFooterIndex.wdHeaderFooterEvenPages
                };

                for (int s = 1; s <= doc.Sections.Count; s++)
                {
                    MSWord.Section section = doc.Sections[s];
                    for (int k = 0; k < indexes.Length; k++)
                    {
                        try
                        {
                            MSWord.HeaderFooter footer = section.Footers[indexes[k]];
                            if (footer == null) continue;
                            ClearHeaderFooterRange(footer);
                            count++;
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("QuickToolsService.DeleteAllFooters: " + ex.Message);
                        }
                    }
                }

                app.StatusBar = "已清空 " + count + " 个页脚";
            });
            return count;
        }

        private static void ClearHeaderFooterRange(MSWord.HeaderFooter headerFooter)
        {
            try
            {
                headerFooter.Range.Delete();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("QuickToolsService.ClearHeaderFooterRange delete: " + ex.Message);
            }

            try
            {
                headerFooter.Range.Text = string.Empty;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("QuickToolsService.ClearHeaderFooterRange text: " + ex.Message);
            }

            try
            {
                headerFooter.Range.ParagraphFormat.Borders[MSWord.WdBorderType.wdBorderBottom].LineStyle = MSWord.WdLineStyle.wdLineStyleNone;
                headerFooter.Range.ParagraphFormat.Borders[MSWord.WdBorderType.wdBorderTop].LineStyle = MSWord.WdLineStyle.wdLineStyleNone;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("QuickToolsService.ClearHeaderFooterRange borders: " + ex.Message);
            }
        }

        public static int DeleteAllImages(MSWord.Application app, bool selectionOnly)
        {
            int count = 0;
            if (app == null) return 0;
            if (app.Documents.Count == 0) return 0;

            WordTransaction.Run(app, "删除全部图片", delegate
            {
                MSWord.Range range = GetScopeRange(app, selectionOnly);

                int inlineCount = 0;
                try
                {
                    inlineCount = range.InlineShapes.Count;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("QuickToolsService.DeleteAllImages inline count: " + ex.Message);
                }
                for (int i = inlineCount; i >= 1; i--)
                {
                    try
                    {
                        MSWord.InlineShape shape = range.InlineShapes[i];
                        if (shape.Type == MSWord.WdInlineShapeType.wdInlineShapePicture ||
                            shape.Type == MSWord.WdInlineShapeType.wdInlineShapeLinkedPicture)
                        {
                            shape.Delete();
                            count++;
                        }
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("QuickToolsService.DeleteAllImages inline: " + ex.Message);
                    }
                }

                if (selectionOnly)
                {
                    try
                    {
                        MSWord.ShapeRange shapes = app.Selection.ShapeRange;
                        if (shapes != null)
                        {
                            for (int i = shapes.Count; i >= 1; i--)
                            {
                                try
                                {
                                    MSWord.Shape shape = shapes[i];
                                    if (shape.Type == MSOffice.MsoShapeType.msoPicture ||
                                        shape.Type == MSOffice.MsoShapeType.msoLinkedPicture)
                                    {
                                        shape.Delete();
                                        count++;
                                    }
                                }
                                catch (Exception ex)
                                {
                                    Debug.WriteLine("QuickToolsService.DeleteAllImages selection shape: " + ex.Message);
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("QuickToolsService.DeleteAllImages selection shapes: " + ex.Message);
                    }
                }
                else
                {
                    try
                    {
                        MSWord.Shapes shapes = app.ActiveDocument.Shapes;
                        for (int i = shapes.Count; i >= 1; i--)
                        {
                            try
                            {
                                MSWord.Shape shape = shapes[i];
                                if (shape.Type == MSOffice.MsoShapeType.msoPicture ||
                                    shape.Type == MSOffice.MsoShapeType.msoLinkedPicture)
                                {
                                    shape.Delete();
                                    count++;
                                }
                            }
                            catch (Exception ex)
                            {
                                Debug.WriteLine("QuickToolsService.DeleteAllImages doc shape: " + ex.Message);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("QuickToolsService.DeleteAllImages doc shapes: " + ex.Message);
                    }
                }

                app.StatusBar = "已删除 " + count + " 张图片";
            });
            return count;
        }

        public static int DeleteAllTables(MSWord.Application app, bool selectionOnly)
        {
            int count = 0;
            if (app == null) return 0;
            if (app.Documents.Count == 0) return 0;

            WordTransaction.Run(app, "删除全部表格", delegate
            {
                MSWord.Tables tables = selectionOnly ? app.Selection.Range.Tables : app.ActiveDocument.Tables;
                int tableCount = 0;
                try
                {
                    tableCount = tables.Count;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("QuickToolsService.DeleteAllTables count: " + ex.Message);
                }

                for (int i = tableCount; i >= 1; i--)
                {
                    try
                    {
                        MSWord.Table table = tables[i];
                        table.Delete();
                        count++;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("QuickToolsService.DeleteAllTables item: " + ex.Message);
                    }
                }

                app.StatusBar = "已删除 " + count + " 个表格";
            });
            return count;
        }

        public static int DeleteAllCharts(MSWord.Application app, bool selectionOnly)
        {
            int count = 0;
            if (app == null) return 0;
            if (app.Documents.Count == 0) return 0;

            WordTransaction.Run(app, "删除全部图表", delegate
            {
                MSWord.Range range = GetScopeRange(app, selectionOnly);

                int inlineCount = 0;
                try
                {
                    inlineCount = range.InlineShapes.Count;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("QuickToolsService.DeleteAllCharts inline count: " + ex.Message);
                }
                for (int i = inlineCount; i >= 1; i--)
                {
                    try
                    {
                        MSWord.InlineShape shape = range.InlineShapes[i];
                        bool isChart = false;
                        try
                        {
                            isChart = IsTrue(shape.HasChart);
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("QuickToolsService.DeleteAllCharts HasChart: " + ex.Message);
                        }
                        if (!isChart)
                        {
                            try
                            {
                                isChart = shape.Type == MSWord.WdInlineShapeType.wdInlineShapeChart;
                            }
                            catch (Exception ex)
                            {
                                Debug.WriteLine("QuickToolsService.DeleteAllCharts type: " + ex.Message);
                            }
                        }
                        if (isChart)
                        {
                            shape.Delete();
                            count++;
                        }
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("QuickToolsService.DeleteAllCharts inline: " + ex.Message);
                    }
                }

                if (selectionOnly)
                {
                    try
                    {
                        MSWord.ShapeRange shapes = app.Selection.ShapeRange;
                        if (shapes != null)
                        {
                            for (int i = shapes.Count; i >= 1; i--)
                            {
                                try
                                {
                                    MSWord.Shape shape = shapes[i];
                                    if (IsTrue(shape.HasChart))
                                    {
                                        shape.Delete();
                                        count++;
                                    }
                                }
                                catch (Exception ex)
                                {
                                    Debug.WriteLine("QuickToolsService.DeleteAllCharts selection shape: " + ex.Message);
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("QuickToolsService.DeleteAllCharts selection shapes: " + ex.Message);
                    }
                }
                else
                {
                    try
                    {
                        MSWord.Shapes shapes = app.ActiveDocument.Shapes;
                        for (int i = shapes.Count; i >= 1; i--)
                        {
                            try
                            {
                                MSWord.Shape shape = shapes[i];
                                if (IsTrue(shape.HasChart))
                                {
                                    shape.Delete();
                                    count++;
                                }
                            }
                            catch (Exception ex)
                            {
                                Debug.WriteLine("QuickToolsService.DeleteAllCharts doc shape: " + ex.Message);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("QuickToolsService.DeleteAllCharts doc shapes: " + ex.Message);
                    }
                }

                app.StatusBar = "已删除 " + count + " 个图表";
            });
            return count;
        }

        public static int ConvertAllTextBoxesToText(MSWord.Application app)
        {
            int count = 0;
            if (app == null) return 0;
            if (app.Documents.Count == 0) return 0;

            WordTransaction.Run(app, "全文文本框转文字", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                List<TextBoxItem> items = new List<TextBoxItem>();

                int shapeCount = 0;
                try
                {
                    shapeCount = doc.Shapes.Count;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("QuickToolsService.ConvertAllTextBoxesToText count: " + ex.Message);
                }

                for (int i = 1; i <= shapeCount; i++)
                {
                    try
                    {
                        MSWord.Shape shape = doc.Shapes[i];
                        if (shape.Type == MSOffice.MsoShapeType.msoGroup)
                        {
                            continue;
                        }

                        bool hasText = false;
                        try
                        {
                            hasText = Convert.ToInt32(shape.TextFrame.HasText) != 0;
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("QuickToolsService.ConvertAllTextBoxesToText HasText: " + ex.Message);
                            hasText = false;
                        }
                        if (!hasText) continue;

                        string text = shape.TextFrame.TextRange.Text;
                        if (text == null) text = string.Empty;
                        text = text.Replace("\v", "\r").Replace("\u000b", "\r");

                        MSWord.Range anchor = shape.Anchor;
                        TextBoxItem item = new TextBoxItem();
                        item.Shape = shape;
                        item.Anchor = anchor;
                        item.Text = text;
                        item.Start = anchor.Start;
                        items.Add(item);
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("QuickToolsService.ConvertAllTextBoxesToText collect: " + ex.Message);
                    }
                }

                // 按锚点倒序处理，避免文档位置变化影响尚未处理的锚点
                items.Sort(delegate(TextBoxItem a, TextBoxItem b)
                {
                    return b.Start.CompareTo(a.Start);
                });

                for (int i = 0; i < items.Count; i++)
                {
                    TextBoxItem item = items[i];
                    try
                    {
                        MSWord.Range insertRange = item.Anchor;
                        insertRange.Collapse(MSWord.WdCollapseDirection.wdCollapseStart);
                        insertRange.InsertBefore(item.Text);
                        item.Shape.Delete();
                        count++;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("QuickToolsService.ConvertAllTextBoxesToText convert: " + ex.Message);
                    }
                }

                app.StatusBar = "已将 " + count + " 个文本框转换为正文文字";
            });
            return count;
        }

        private sealed class TextBoxItem
        {
            public MSWord.Shape Shape { get; set; }
            public MSWord.Range Anchor { get; set; }
            public string Text { get; set; }
            public int Start { get; set; }
        }

        private static MSWord.Range GetScopeRange(MSWord.Application app, bool selectionOnly)
        {
            if (selectionOnly)
            {
                return app.Selection.Range;
            }
            return app.ActiveDocument.Content;
        }

        private static int CountMatches(MSWord.Range source, string findText)
        {
            int count = 0;
            MSWord.Range search = source.Duplicate;
            try
            {
                search.Find.ClearFormatting();
                search.Find.Replacement.ClearFormatting();
                while (search.Find.Execute(findText, false, false, false, false, false, true,
                    MSWord.WdFindWrap.wdFindStop, false, string.Empty, MSWord.WdReplace.wdReplaceNone))
                {
                    count++;
                    if (search.Start >= source.End) break;
                    search.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);
                    if (search.Start >= source.End) break;
                    search.End = source.End;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("QuickToolsService.CountMatches: " + ex.Message);
            }
            finally
            {
                try
                {
                    search.Find.ClearFormatting();
                    search.Find.Replacement.ClearFormatting();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("QuickToolsService.CountMatches cleanup: " + ex.Message);
                }
            }
            return count;
        }

        private static void ReplaceAll(MSWord.Range source, string findText, string replaceText)
        {
            MSWord.Range target = source.Duplicate;
            target.Find.ClearFormatting();
            target.Find.Replacement.ClearFormatting();
            target.Find.Execute(findText, false, false, false, false, false, true,
                MSWord.WdFindWrap.wdFindStop, false, replaceText, MSWord.WdReplace.wdReplaceAll);
            target.Find.ClearFormatting();
            target.Find.Replacement.ClearFormatting();
        }

        private static bool IsTrue(object value)
        {
            if (value == null) return false;
            try
            {
                return Convert.ToInt32(value) != 0;
            }
            catch
            {
                return false;
            }
        }

        #endregion

        #region (4) 快捷打印

        public static void PrintAll(MSWord.Application app)
        {
            Print(app, "直接打印", MSWord.WdPrintOutRange.wdPrintAllDocument, MSWord.WdPrintOutPages.wdPrintAllPages);
        }

        public static void PrintCurrentPage(MSWord.Application app)
        {
            Print(app, "打印当页", MSWord.WdPrintOutRange.wdPrintCurrentPage, MSWord.WdPrintOutPages.wdPrintAllPages);
        }

        public static void PrintOddPages(MSWord.Application app)
        {
            Print(app, "打印奇数页", MSWord.WdPrintOutRange.wdPrintAllDocument, MSWord.WdPrintOutPages.wdPrintOddPagesOnly);
        }

        public static void PrintEvenPages(MSWord.Application app)
        {
            Print(app, "打印偶数页", MSWord.WdPrintOutRange.wdPrintAllDocument, MSWord.WdPrintOutPages.wdPrintEvenPagesOnly);
        }

        private static void Print(MSWord.Application app, string title, MSWord.WdPrintOutRange printRange, MSWord.WdPrintOutPages pageType)
        {
            if (app == null) return;
            if (app.Documents.Count == 0)
            {
                app.StatusBar = "没有打开的文档，无法打印";
                return;
            }

            MSWord.Document doc = null;
            try
            {
                doc = app.ActiveDocument;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("QuickToolsService.Print active document: " + ex.Message);
            }
            if (doc == null)
            {
                app.StatusBar = "没有活动文档，无法打印";
                return;
            }

            try
            {
                app.StatusBar = "正在" + title + "...";
                object missing = Type.Missing;
                object rangeObj = printRange;
                object pageTypeObj = pageType;
                doc.PrintOut(
                    ref missing, ref missing, ref rangeObj, ref missing,
                    ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref pageTypeObj, ref missing, ref missing,
                    ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing);
                app.StatusBar = title + "已发送到打印机";
            }
            catch (Exception ex)
            {
                MessageBox.Show("打印失败：" + ex.Message + "\r\n\r\n请检查打印机是否已连接并就绪。",
                    "小恐龙公文排版助手", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                try
                {
                    app.StatusBar = title + "失败";
                }
                catch (Exception inner)
                {
                    Debug.WriteLine("QuickToolsService.Print status: " + inner.Message);
                }
            }
        }

        #endregion
    }
}
