using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using MSOffice = Microsoft.Office.Core;
using 公文排版.Models;

namespace 公文排版.Services
{
    /// <summary>公文表格美化风格。</summary>
    public enum OfficialTableStyle
    {
        /// <summary>标准公文网格表：外框 1pt，内线 0.5pt。</summary>
        GridTable,
        /// <summary>三线表：顶线/底线 1.5pt，表头下线 0.75pt，无竖线。</summary>
        ThreeLineTable
    }

    /// <summary>
    /// Task B3：一键公文表格美化与图片去缩进等比居中。
    /// 所有修改文档的方法均通过 WordTransaction.Run 包裹，确保一步 Ctrl+Z 完整撤销。
    /// </summary>
    public static class TableImageService
    {
        private const string DefaultLatinFont = "Times New Roman";
        private const string ChineseTableFont = "仿宋";

        /// <summary>
        /// 一键美化表格：清缩进、统一字体字号、垂直居中、表头加粗居中、禁止跨页断行、首行跨页重复、撑满版心并按风格设置边框。
        /// </summary>
        public static void FormatTables(MSWord.Application app, FormatPreset preset, OfficialTableStyle style, float tableFontSizePt = 12f)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;
            if (tableFontSizePt <= 0f) tableFontSizePt = 12f;

            List<MSWord.Table> targets = ResolveTargetTables(app, "表格美化", true);
            if (targets == null || targets.Count == 0) return;

            string latin = ResolveLatinFont(preset);
            string undoName = style == OfficialTableStyle.ThreeLineTable ? "三线表美化" : "标准网格表美化";

            WordTransaction.Run(app, undoName, delegate
            {
                int okCount = 0;
                for (int i = 0; i < targets.Count; i++)
                {
                    try
                    {
                        FormatSingleTable(targets[i], latin, style, tableFontSizePt);
                        okCount++;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("TableImageService.FormatTables: " + ex.Message);
                    }
                }
                app.StatusBar = "已完成 " + okCount + " 个表格的美化";
            });
        }

        /// <summary>将当前光标所在表格（或选区包含的表格）首行设为跨页重复表头，并禁止跨页断行。</summary>
        public static void SetRepeatHeaderRow(MSWord.Application app)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            List<MSWord.Table> targets = ResolveRepeatHeaderTargets(app);
            if (targets == null || targets.Count == 0) return;

            WordTransaction.Run(app, "设置跨页表头", delegate
            {
                int count = 0;
                for (int i = 0; i < targets.Count; i++)
                {
                    try
                    {
                        if (SetFirstRowAsHeader(targets[i])) count++;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("TableImageService.SetRepeatHeaderRow: " + ex.Message);
                    }
                }
                app.StatusBar = "已将 " + count + " 个表格的首行设为跨页重复表头";
            });
        }

        /// <summary>按当前节版心宽度自适应撑满表格宽度（自动兼容竖页与横向节）。</summary>
        public static void FitTablesToMargin(MSWord.Application app)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            List<MSWord.Table> targets = ResolveTargetTables(app, "撑满版心", true);
            if (targets == null || targets.Count == 0) return;

            WordTransaction.Run(app, "表格撑满版心", delegate
            {
                int okCount = 0;
                for (int i = 0; i < targets.Count; i++)
                {
                    try
                    {
                        FitSingleTableToMargin(targets[i]);
                        okCount++;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("TableImageService.FitTablesToMargin: " + ex.Message);
                    }
                }
                app.StatusBar = "已将 " + okCount + " 个表格撑满当前节版心";
            });
        }

        /// <summary>
        /// 图片去缩进居中：全文模式先将浮动图片转为嵌入型（不触碰页眉/页脚），再对目标范围内图片清缩进、居中并按版心宽度等比缩放。
        /// </summary>
        public static void CenterAndScaleImages(MSWord.Application app, bool selectionOnly)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            WordTransaction.Run(app, "图片居中", delegate
            {
                MSWord.Document doc = app.ActiveDocument;
                int converted = 0;
                int normalized = 0;
                int scaled = 0;

                if (!selectionOnly)
                {
                    int shapeCount = 0;
                    try
                    {
                        shapeCount = doc.Shapes.Count;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("TableImageService.CenterAndScaleImages shapes count: " + ex.Message);
                    }

                    for (int i = shapeCount; i >= 1; i--)
                    {
                        try
                        {
                            MSWord.Shape shape = doc.Shapes[i];
                            MSOffice.MsoShapeType shapeType = shape.Type;
                            if (shapeType == MSOffice.MsoShapeType.msoPicture ||
                                shapeType == MSOffice.MsoShapeType.msoLinkedPicture)
                            {
                                shape.ConvertToInlineShape();
                                converted++;
                            }
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("TableImageService.CenterAndScaleImages convert: " + ex.Message);
                        }
                    }
                }

                MSWord.InlineShapes inlineShapes = null;
                try
                {
                    inlineShapes = selectionOnly ? app.Selection.Range.InlineShapes : doc.InlineShapes;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("TableImageService.CenterAndScaleImages inline collection: " + ex.Message);
                }

                if (inlineShapes != null)
                {
                    int total = 0;
                    try
                    {
                        total = inlineShapes.Count;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("TableImageService.CenterAndScaleImages inline count: " + ex.Message);
                    }

                    for (int i = 1; i <= total; i++)
                    {
                        try
                        {
                            MSWord.InlineShape inline = inlineShapes[i];
                            MSWord.WdInlineShapeType inlineType = inline.Type;
                            if (inlineType != MSWord.WdInlineShapeType.wdInlineShapePicture &&
                                inlineType != MSWord.WdInlineShapeType.wdInlineShapeLinkedPicture)
                            {
                                continue;
                            }

                            MSWord.Range inlineRange = inline.Range;

                            try
                            {
                                MSWord.ParagraphFormat pf = inlineRange.Paragraphs[1].Range.ParagraphFormat;
                                pf.CharacterUnitFirstLineIndent = 0;
                                pf.FirstLineIndent = 0;
                                pf.CharacterUnitLeftIndent = 0;
                                pf.LeftIndent = 0;
                                pf.CharacterUnitRightIndent = 0;
                                pf.RightIndent = 0;
                                pf.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphCenter;
                                pf.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceSingle;
                            }
                            catch (Exception ex)
                            {
                                Debug.WriteLine("TableImageService.CenterAndScaleImages paragraph: " + ex.Message);
                            }

                            float usableWidthPt = GetUsableWidth(inlineRange);
                            try
                            {
                                inline.LockAspectRatio = MSOffice.MsoTriState.msoTrue;
                                if (usableWidthPt > 0f && inline.Width > usableWidthPt)
                                {
                                    inline.Width = usableWidthPt;
                                    scaled++;
                                }
                            }
                            catch (Exception ex)
                            {
                                Debug.WriteLine("TableImageService.CenterAndScaleImages scale: " + ex.Message);
                            }

                            normalized++;
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("TableImageService.CenterAndScaleImages inline: " + ex.Message);
                        }
                    }
                }

                app.StatusBar = "已规范 " + normalized + " 张图片（转为嵌入型 " + converted + " 张，等比缩放 " + scaled + " 张）";
            });
        }

        #region 内部实现

        private static string ResolveLatinFont(FormatPreset preset)
        {
            if (preset != null && !string.IsNullOrWhiteSpace(preset.LatinFontName))
            {
                return preset.LatinFontName;
            }
            return DefaultLatinFont;
        }

        /// <summary>
        /// 解析目标表格：光标在表格内取当前表格；选区含表格取选区内全部表格；否则询问是否处理全文全部表格。
        /// </summary>
        private static List<MSWord.Table> ResolveTargetTables(MSWord.Application app, string title, bool askAllWhenNoTable)
        {
            List<MSWord.Table> result = new List<MSWord.Table>();
            if (app == null || app.Documents.Count == 0) return result;

            bool inTable = false;
            try
            {
                inTable = Convert.ToBoolean(app.Selection.Information[MSWord.WdInformation.wdWithInTable]);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.ResolveTargetTables wdWithInTable: " + ex.Message);
            }

            if (inTable)
            {
                try
                {
                    MSWord.Table current = app.Selection.Tables[1];
                    if (current != null) result.Add(current);
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("TableImageService.ResolveTargetTables current table: " + ex.Message);
                }
                if (result.Count > 0) return result;
            }

            try
            {
                MSWord.Tables selectionTables = app.Selection.Tables;
                int count = selectionTables.Count;
                for (int i = 1; i <= count; i++)
                {
                    try
                    {
                        MSWord.Table t = selectionTables[i];
                        if (t != null) result.Add(t);
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("TableImageService.ResolveTargetTables selection table: " + ex.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.ResolveTargetTables selection tables: " + ex.Message);
            }

            if (result.Count > 0) return result;

            int docTableCount = 0;
            try
            {
                docTableCount = app.ActiveDocument.Tables.Count;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.ResolveTargetTables doc tables count: " + ex.Message);
            }

            if (docTableCount == 0)
            {
                MessageBox.Show("当前文档中没有可处理的表格。", title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return result;
            }

            if (askAllWhenNoTable)
            {
                DialogResult dr = MessageBox.Show("当前光标不在表格内且未选中表格，是否处理全文全部表格？", title,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (dr != DialogResult.Yes) return result;
            }

            try
            {
                MSWord.Tables docTables = app.ActiveDocument.Tables;
                for (int i = 1; i <= docTables.Count; i++)
                {
                    try
                    {
                        MSWord.Table t = docTables[i];
                        if (t != null) result.Add(t);
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("TableImageService.ResolveTargetTables doc table: " + ex.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.ResolveTargetTables doc tables: " + ex.Message);
            }

            return result;
        }

        /// <summary>解析「跨页表头」的目标表格：仅处理当前表格或选区内的表格，不在表内则提示。</summary>
        private static List<MSWord.Table> ResolveRepeatHeaderTargets(MSWord.Application app)
        {
            List<MSWord.Table> result = new List<MSWord.Table>();
            if (app == null || app.Documents.Count == 0) return result;

            bool inTable = false;
            try
            {
                inTable = Convert.ToBoolean(app.Selection.Information[MSWord.WdInformation.wdWithInTable]);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.ResolveRepeatHeaderTargets wdWithInTable: " + ex.Message);
            }

            if (inTable)
            {
                try
                {
                    MSWord.Table current = app.Selection.Tables[1];
                    if (current != null) result.Add(current);
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("TableImageService.ResolveRepeatHeaderTargets current table: " + ex.Message);
                }
                if (result.Count > 0) return result;
            }

            try
            {
                MSWord.Tables selectionTables = app.Selection.Tables;
                int count = selectionTables.Count;
                for (int i = 1; i <= count; i++)
                {
                    try
                    {
                        MSWord.Table t = selectionTables[i];
                        if (t != null) result.Add(t);
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("TableImageService.ResolveRepeatHeaderTargets selection table: " + ex.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.ResolveRepeatHeaderTargets selection tables: " + ex.Message);
            }

            if (result.Count == 0)
            {
                MessageBox.Show("请将光标置于表格内。", "跨页表头", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            return result;
        }

        private static void FormatSingleTable(MSWord.Table table, string latin, OfficialTableStyle style, float fontSizePt)
        {
            if (table == null) return;

            // 1. 整表段落格式：清缩进、段前段后 0、单倍行距（整表 Range 操作，规避合并单元格 Rows/Columns 异常）
            try
            {
                MSWord.ParagraphFormat pf = table.Range.ParagraphFormat;
                pf.CharacterUnitFirstLineIndent = 0;
                pf.FirstLineIndent = 0;
                pf.CharacterUnitLeftIndent = 0;
                pf.LeftIndent = 0;
                pf.CharacterUnitRightIndent = 0;
                pf.RightIndent = 0;
                pf.SpaceBefore = 0f;
                pf.SpaceAfter = 0f;
                pf.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceSingle;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.FormatSingleTable range format: " + ex.Message);
            }

            // 2. 逐单元格统一字体字号、清缩进、垂直居中；表头首行加粗居中
            try
            {
                foreach (MSWord.Cell cell in table.Range.Cells)
                {
                    try
                    {
                        MSWord.Range cellRange = cell.Range;
                        bool isHeader = false;
                        try
                        {
                            isHeader = cell.RowIndex == 1;
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("TableImageService.FormatSingleTable row index: " + ex.Message);
                            isHeader = false;
                        }

                        cellRange.Font.NameFarEast = ChineseTableFont;
                        cellRange.Font.NameAscii = latin;
                        cellRange.Font.NameOther = latin;
                        cellRange.Font.Size = fontSizePt;
                        cellRange.Font.Bold = isHeader ? 1 : 0;
                        cellRange.Font.Italic = 0;

                        MSWord.ParagraphFormat pf = cellRange.ParagraphFormat;
                        pf.CharacterUnitFirstLineIndent = 0;
                        pf.FirstLineIndent = 0;
                        pf.CharacterUnitLeftIndent = 0;
                        pf.LeftIndent = 0;
                        pf.CharacterUnitRightIndent = 0;
                        pf.RightIndent = 0;
                        if (isHeader)
                        {
                            pf.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphCenter;
                        }

                        try
                        {
                            cell.VerticalAlignment = MSWord.WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("TableImageService.FormatSingleTable vertical alignment: " + ex.Message);
                        }
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("TableImageService.FormatSingleTable cell: " + ex.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.FormatSingleTable cells: " + ex.Message);
            }

            // 3. 禁止单行跨页撕裂
            try
            {
                foreach (MSWord.Row row in table.Rows)
                {
                    try
                    {
                        row.AllowBreakAcrossPages = 0;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("TableImageService.FormatSingleTable row break: " + ex.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.FormatSingleTable rows: " + ex.Message);
            }

            // 4. 首行跨页重复
            SetFirstRowAsHeader(table);

            // 5. 撑满当前节版心
            FitSingleTableToMargin(table);

            // 6. 边框风格
            ApplyTableBorders(table, style);
        }

        /// <summary>安全设置首行跨页重复与禁止跨页断行（含合并单元格异常兜底）。</summary>
        private static bool SetFirstRowAsHeader(MSWord.Table table)
        {
            if (table == null) return false;

            try
            {
                MSWord.Row first = table.Rows.First;
                if (first != null)
                {
                    first.HeadingFormat = -1;
                    first.AllowBreakAcrossPages = 0;
                    return true;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.SetFirstRowAsHeader rows: " + ex.Message);
            }

            try
            {
                MSWord.Row first = table.Range.Rows[1];
                if (first != null)
                {
                    first.HeadingFormat = -1;
                    first.AllowBreakAcrossPages = 0;
                    return true;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.SetFirstRowAsHeader range rows: " + ex.Message);
            }

            return false;
        }

        /// <summary>表格居中并撑满所在节的可用版心宽度。</summary>
        private static void FitSingleTableToMargin(MSWord.Table table)
        {
            if (table == null) return;

            float usableWidthPt = GetUsableWidth(table.Range);

            try
            {
                table.Rows.Alignment = MSWord.WdRowAlignment.wdAlignRowCenter;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.FitSingleTableToMargin alignment: " + ex.Message);
            }

            try
            {
                table.AutoFitBehavior(MSWord.WdAutoFitBehavior.wdAutoFitWindow);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.FitSingleTableToMargin autofit: " + ex.Message);
            }

            if (usableWidthPt > 0f)
            {
                try
                {
                    table.PreferredWidthType = MSWord.WdPreferredWidthType.wdPreferredWidthPoints;
                    table.PreferredWidth = usableWidthPt;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("TableImageService.FitSingleTableToMargin preferred width: " + ex.Message);
                }
            }
        }

        /// <summary>读取 Range 所在节的可用版心宽度（pt），自动兼容竖页与横向节。</summary>
        private static float GetUsableWidth(MSWord.Range range)
        {
            if (range == null) return 0f;
            try
            {
                MSWord.PageSetup ps = range.Sections[1].PageSetup;
                float usable = ps.PageWidth - ps.LeftMargin - ps.RightMargin;
                if (usable > 0f) return usable;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.GetUsableWidth: " + ex.Message);
            }
            return 0f;
        }

        private static void ApplyTableBorders(MSWord.Table table, OfficialTableStyle style)
        {
            if (table == null) return;

            MSWord.Borders borders = null;
            try
            {
                borders = table.Borders;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.ApplyTableBorders borders: " + ex.Message);
            }
            if (borders == null) return;

            if (style == OfficialTableStyle.GridTable)
            {
                // 标准公文网格表：外框 1pt、内线 0.5pt、黑色
                SetBorder(borders, MSWord.WdBorderType.wdBorderTop, MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth100pt);
                SetBorder(borders, MSWord.WdBorderType.wdBorderBottom, MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth100pt);
                SetBorder(borders, MSWord.WdBorderType.wdBorderLeft, MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth100pt);
                SetBorder(borders, MSWord.WdBorderType.wdBorderRight, MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth100pt);
                SetBorder(borders, MSWord.WdBorderType.wdBorderInsideHorizontal, MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth050pt);
                SetBorder(borders, MSWord.WdBorderType.wdBorderInsideVertical, MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth050pt);
            }
            else
            {
                // 三线表：顶线/底线 1.5pt，无竖线与内横线，表头首行底线 0.75pt
                SetBorder(borders, MSWord.WdBorderType.wdBorderTop, MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth150pt);
                SetBorder(borders, MSWord.WdBorderType.wdBorderBottom, MSWord.WdLineStyle.wdLineStyleSingle, MSWord.WdLineWidth.wdLineWidth150pt);
                SetBorder(borders, MSWord.WdBorderType.wdBorderLeft, MSWord.WdLineStyle.wdLineStyleNone, MSWord.WdLineWidth.wdLineWidth050pt);
                SetBorder(borders, MSWord.WdBorderType.wdBorderRight, MSWord.WdLineStyle.wdLineStyleNone, MSWord.WdLineWidth.wdLineWidth050pt);
                SetBorder(borders, MSWord.WdBorderType.wdBorderInsideHorizontal, MSWord.WdLineStyle.wdLineStyleNone, MSWord.WdLineWidth.wdLineWidth050pt);
                SetBorder(borders, MSWord.WdBorderType.wdBorderInsideVertical, MSWord.WdLineStyle.wdLineStyleNone, MSWord.WdLineWidth.wdLineWidth050pt);

                ApplyHeaderBottomBorder(table);
            }
        }

        private static void SetBorder(MSWord.Borders borders, MSWord.WdBorderType borderType, MSWord.WdLineStyle lineStyle, MSWord.WdLineWidth lineWidth)
        {
            if (borders == null) return;
            try
            {
                MSWord.Border border = borders[borderType];
                border.LineStyle = lineStyle;
                if (lineStyle != MSWord.WdLineStyle.wdLineStyleNone)
                {
                    border.LineWidth = lineWidth;
                    border.Color = MSWord.WdColor.wdColorBlack;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.SetBorder " + borderType + ": " + ex.Message);
            }
        }

        /// <summary>三线表表头首行底线 0.75pt（行级失败时退回逐单元格设置，兼容合并单元格表头）。</summary>
        private static void ApplyHeaderBottomBorder(MSWord.Table table)
        {
            if (table == null) return;

            bool applied = false;
            try
            {
                MSWord.Row firstRow = table.Rows[1];
                if (firstRow != null)
                {
                    MSWord.Border border = firstRow.Borders[MSWord.WdBorderType.wdBorderBottom];
                    border.LineStyle = MSWord.WdLineStyle.wdLineStyleSingle;
                    border.LineWidth = MSWord.WdLineWidth.wdLineWidth075pt;
                    border.Color = MSWord.WdColor.wdColorBlack;
                    applied = true;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.ApplyHeaderBottomBorder row: " + ex.Message);
            }

            if (applied) return;

            try
            {
                foreach (MSWord.Cell cell in table.Range.Cells)
                {
                    try
                    {
                        if (cell.RowIndex != 1) continue;
                        MSWord.Border border = cell.Borders[MSWord.WdBorderType.wdBorderBottom];
                        border.LineStyle = MSWord.WdLineStyle.wdLineStyleSingle;
                        border.LineWidth = MSWord.WdLineWidth.wdLineWidth075pt;
                        border.Color = MSWord.WdColor.wdColorBlack;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("TableImageService.ApplyHeaderBottomBorder cell: " + ex.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TableImageService.ApplyHeaderBottomBorder cells: " + ex.Message);
            }
        }

        #endregion
    }
}
