using System;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using Microsoft.Office.Tools.Ribbon;
using 公文排版.Services;

namespace 公文排版
{
    public partial class Ribbon1
    {
        /// <summary>显示/切换页面设置对话框</summary>
        private void btnPaper_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                // Word 2007/2010 走模态对话框，避免 Ribbon 状态与窗体生命周期冲突
                if (wps.Contains("2010") || wps.Contains("2007"))
                {
                    using (var dlg = new frmPaperSetup())
                        dlg.ShowDialog();
                    btnPaper.Checked = false;
                    return;
                }

                if (fp == null || fp.IsDisposed)
                {
                    fp = new frmPaperSetup();
                    var clsWinWrap = new ClsWinWrap(WordApp.ActiveWindow.Hwnd);
                    clsWinWrap.Show(fp);
                    btnPaper.Checked = true;
                }
                else
                {
                    WordApp.StatusBar = "页面设置对话框已打开";
                    fp.Activate();
                    btnPaper.Checked = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source,
                    "打开页面设置时出错", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                btnPaper.Checked = false;
            }
        }

        /// <summary>中文缩进：首行缩进 2 字符</summary>
        private void btnInsert2_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                WordTransaction.Run(WordApp, "首行缩进2字符", delegate
                {
                    WordApp.Selection.ParagraphFormat.CharacterUnitFirstLineIndent = 2;
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "中文缩进时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        /// <summary>段落顶格：清除首行缩进、左缩进</summary>
        private void btnLeft_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                WordTransaction.Run(WordApp, "段落顶格", delegate
                {
                    WordApp.Selection.ParagraphFormat.CharacterUnitFirstLineIndent = 0;
                    WordApp.Selection.ParagraphFormat.FirstLineIndent = 0;
                    WordApp.Selection.ParagraphFormat.LeftIndent = 0;
                    WordApp.Selection.ParagraphFormat.CharacterUnitLeftIndent = 0;
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "段落顶格时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        /// <summary>删除当前页页眉横线</summary>
        private void btnHeadNoLine_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                var undo = WordApp.UndoRecord;
                undo.StartCustomRecord("删除页眉横线");
                WordApp.ScreenUpdating = false;

                if (WordApp.ActiveWindow.ActivePane.View.SeekView != MSWord.WdSeekView.wdSeekCurrentPageHeader)
                    WordApp.ActiveWindow.ActivePane.View.SeekView = MSWord.WdSeekView.wdSeekCurrentPageHeader;

                WordApp.Selection.WholeStory();
                WordApp.Selection.Borders[MSWord.WdBorderType.wdBorderBottom].LineStyle = MSWord.WdLineStyle.wdLineStyleNone;

                WordApp.ActiveWindow.ActivePane.View.SeekView = MSWord.WdSeekView.wdSeekMainDocument;
                undo.EndCustomRecord();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "删除页眉横线失败",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
            finally
            {
                WordApp.ScreenUpdating = true;
            }
        }

        /// <summary>编号转文字（全文转换）</summary>
        private void BtnNum2Txt_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                var dr = MessageBox.Show(
                    "编号转换为文字后,现有的项目将无法自动编号.\r\n你确定要继续吗?",
                    "编号转为文字", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (dr != DialogResult.OK) return;

                var undo = WordApp.UndoRecord;
                undo.StartCustomRecord("编号转为文字");
                WordApp.ActiveDocument.Content.ListFormat.ConvertNumbersToText();
                undo.EndCustomRecord();
                WordApp.StatusBar = "编号已全部转为文字形式!";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "编号转文字时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void ShowQuickToolError(string actionName, Exception ex)
        {
            MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, actionName + "时出错",
                MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
        }

        private void btnMarginOfficial_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyOfficialMargins(WordApp); }
            catch (Exception ex) { ShowQuickToolError("应用公文边距", ex); }
        }

        private void btnMarginLetter_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyLetterMargins(WordApp); }
            catch (Exception ex) { ShowQuickToolError("应用信函边距", ex); }
        }

        private void btnMarginDefault_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyDefaultMargins(WordApp); }
            catch (Exception ex) { ShowQuickToolError("应用默认边距", ex); }
        }

        private void btnPageOrientation_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.TogglePageOrientation(WordApp); }
            catch (Exception ex) { ShowQuickToolError("切换页面方向", ex); }
        }

        private void btnInsertPortraitPage_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.InsertPortraitPage(WordApp); }
            catch (Exception ex) { ShowQuickToolError("插入竖页", ex); }
        }

        private void btnRemoveBindLine_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.RemoveBindingLine(WordApp); }
            catch (Exception ex) { ShowQuickToolError("删除装订线", ex); }
        }

        private void btnIndentLeft1_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyIndent(WordApp, 1f, 0f); }
            catch (Exception ex) { ShowQuickToolError("设置左空1字", ex); }
        }

        private void btnIndentLeft2_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyIndent(WordApp, 2f, 0f); }
            catch (Exception ex) { ShowQuickToolError("设置左空2字", ex); }
        }

        private void btnIndentRight1_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyIndent(WordApp, 0f, 1f); }
            catch (Exception ex) { ShowQuickToolError("设置右空1字", ex); }
        }

        private void btnIndentRight2_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyIndent(WordApp, 0f, 2f); }
            catch (Exception ex) { ShowQuickToolError("设置右空2字", ex); }
        }

        private void btnIndentRight4_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyIndent(WordApp, 0f, 4f); }
            catch (Exception ex) { ShowQuickToolError("设置右空4字", ex); }
        }

        private void btnSpacingFixed28_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyFixedLineSpacing(WordApp, 28f); }
            catch (Exception ex) { ShowQuickToolError("设置固定28磅行距", ex); }
        }

        private void btnSpacingFixed2895_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyFixedLineSpacing(WordApp, 28.95f); }
            catch (Exception ex) { ShowQuickToolError("设置固定28.95磅行距", ex); }
        }

        private void btnSpacingFixed12_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyFixedLineSpacing(WordApp, 12f); }
            catch (Exception ex) { ShowQuickToolError("设置固定12磅行距", ex); }
        }

        private void btnSpacingSingle_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyMultipleLineSpacing(WordApp, 1f); }
            catch (Exception ex) { ShowQuickToolError("设置单倍行距", ex); }
        }

        private void btnSpacing12_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyMultipleLineSpacing(WordApp, 1.2f); }
            catch (Exception ex) { ShowQuickToolError("设置1.2倍行距", ex); }
        }

        private void btnSpacing15_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyMultipleLineSpacing(WordApp, 1.5f); }
            catch (Exception ex) { ShowQuickToolError("设置1.5倍行距", ex); }
        }

        private void btnSpacing2_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyMultipleLineSpacing(WordApp, 2f); }
            catch (Exception ex) { ShowQuickToolError("设置2倍行距", ex); }
        }

        private void btnSpacing25_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ApplyMultipleLineSpacing(WordApp, 2.5f); }
            catch (Exception ex) { ShowQuickToolError("设置2.5倍行距", ex); }
        }
    }
}