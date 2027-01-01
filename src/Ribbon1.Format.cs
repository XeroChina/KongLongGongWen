using System;
using System.Windows.Forms;
using Microsoft.Office.Tools.Ribbon;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Services;

namespace 公文排版
{
    public partial class Ribbon1
    {
        /// <summary>查找替换。selectionOnly 为 true 时仅替换选区，false 时全文替换。</summary>
        private void WordReplace(bool wildcard, string findString, string replaceString, bool selectionOnly = false)
        {
            try
            {
                MSWord.Range target = selectionOnly ? WordApp.Selection.Range.Duplicate : WordApp.ActiveDocument.Content.Duplicate;
                target.Find.ClearFormatting();
                target.Find.Replacement.ClearFormatting();
                target.Find.Execute(
                    findString,
                    false,
                    false,
                    wildcard,
                    false,
                    false,
                    true,
                    MSWord.WdFindWrap.wdFindStop,
                    false,
                    replaceString,
                    MSWord.WdReplace.wdReplaceAll);
                target.Find.ClearFormatting();
                target.Find.Replacement.ClearFormatting();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "排版替换功能出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        /// <summary>
        /// 获取操作范围：若用户有选区则返回 true 且 selectionOnly=true；
        /// 若无选区则弹窗确认是否全局执行，确定返回 true 且 selectionOnly=false，取消返回 false。
        /// </summary>
        private bool TryGetOperationScope(string title, out bool selectionOnly)
        {
            if (WordApp.Selection.Characters.Count > 1)
            {
                selectionOnly = true;
                return true;
            }

            DialogResult dr = MessageBox.Show("您未选定范围，将执行全局操作！", title,
                MessageBoxButtons.OKCancel, MessageBoxIcon.Warning);
            selectionOnly = false;
            return dr != DialogResult.Cancel;
        }

        // ==================== Task C4：合规体检与清洁定稿 ====================

        private void btnAuditPane_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                Globals.ThisAddIn.ToggleAuditTaskPane();
            }
            catch (Exception ex) { ShowQuickToolError("格式体检", ex); }
        }

        private void btnCleanFinalPlan_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                using (frmSanitizeOptions dlg = new frmSanitizeOptions(true))
                {
                    if (dlg.ShowDialog() != DialogResult.OK) return;
                    SanitizeReport report = SanitizeService.ExecuteSanitize(WordApp, dlg.Options);
                    if (report != null && report.Succeeded)
                    {
                        MessageBox.Show(report.BuildSummary(), "一键清洁定稿",
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            catch (Exception ex) { ShowQuickToolError("一键清洁定稿", ex); }
        }

        private void btnDesensitize_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                using (frmSanitizeOptions dlg = new frmSanitizeOptions(true))
                {
                    if (dlg.ShowDialog() != DialogResult.OK) return;
                    SanitizeReport report = SanitizeService.ExecuteSanitize(WordApp, dlg.Options);
                    if (report != null && report.Succeeded)
                    {
                        MessageBox.Show(report.BuildSummary(), "脱敏清理",
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            catch (Exception ex) { ShowQuickToolError("脱敏清理", ex); }
        }

        private void btnFormatFullLine_Click(object sender, RibbonControlEventArgs e)
        {
            bool selectionOnly;
            if (!TryGetOperationScope("断句重排", out selectionOnly)) return;
            WordTransaction.Run(WordApp, "断句重排", delegate
            {
                WordReplace(true, "([!。：！？])^13@", "\\1", selectionOnly);
            });
        }

        private void btnFormatDelEmptyLine_Click(object sender, RibbonControlEventArgs e)
        {
            int n = 0;
            try
            {
                bool selectionOnly;
                if (!TryGetOperationScope("删除空行", out selectionOnly)) return;

                MSWord.Paragraphs p = selectionOnly ? WordApp.Selection.Paragraphs : WordApp.ActiveDocument.Paragraphs;
                WordTransaction.Run(WordApp, "删除空行", delegate
                {
                    for (int idx = p.Count; idx >= 1; idx--)
                    {
                        MSWord.Paragraph para = p[idx];
                        if (para.Range.Text.Trim().Length <= 0 && para.Range.ShapeRange.Count == 0)
                        {
                            para.Range.Delete();
                            n++;
                        }
                    }
                });
                WordApp.StatusBar = "已删除 " + n + " 个空行!";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "删除空行时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnFormatDelSelectEmptyLine_Click(object sender, RibbonControlEventArgs e)
        {
            int n = 0;
            try
            {
                MSWord.Paragraphs p = WordApp.Selection.Paragraphs;
                WordTransaction.Run(WordApp, "删除选区空行", delegate
                {
                    for (int idx = p.Count; idx >= 1; idx--)
                    {
                        MSWord.Paragraph para = p[idx];
                        if (para.Range.Text.Trim().Length <= 0 && para.Range.ShapeRange.Count == 0)
                        {
                            para.Range.Delete();
                            n++;
                        }
                    }
                });
                WordApp.StatusBar = "已删除 " + n + " 个空行!";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "删除空行时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnFormatDelSpace_Click(object sender, RibbonControlEventArgs e)
        {
            bool selectionOnly;
            if (!TryGetOperationScope("删除空白", out selectionOnly)) return;
            WordTransaction.Run(WordApp, "删除空白", delegate
            {
                WordReplace(false, "^w", "", selectionOnly);
                WordReplace(false, "　", "", selectionOnly);
            });
        }

        private void btnFormatR2N_Click(object sender, RibbonControlEventArgs e)
        {
            bool selectionOnly;
            if (!TryGetOperationScope("换行符转回车", out selectionOnly)) return;
            WordTransaction.Run(WordApp, "换行符转回车", delegate
            {
                WordReplace(false, "^l", "^p", selectionOnly);
            });
        }

        private void btnFormatDelGraphic_Click(object sender, RibbonControlEventArgs e)
        {
            bool selectionOnly;
            if (!TryGetOperationScope("删除图形", out selectionOnly)) return;
            WordTransaction.Run(WordApp, "删除图形", delegate
            {
                WordReplace(false, "^g", "", selectionOnly);
            });
        }

        private void btnFormatRemoveURL_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                bool selectionOnly;
                if (!TryGetOperationScope("移走链接", out selectionOnly)) return;
                WordTransaction.Run(WordApp, "移走链接", delegate
                {
                    if (selectionOnly)
                    {
                        WordApp.Selection.Fields.Unlink();
                    }
                    else
                    {
                        WordApp.ActiveDocument.Fields.Unlink();
                    }
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void btnFormatDelSelectSpace_Click(object sender, RibbonControlEventArgs e)
        {
            bool selectionOnly;
            if (!TryGetOperationScope("删除半角空格", out selectionOnly)) return;
            WordTransaction.Run(WordApp, "删除半角空格", delegate
            {
                WordReplace(false, " ", "", selectionOnly);
            });
        }

        private void btnFormatAddSpace_Click(object sender, RibbonControlEventArgs e)
        {
            bool selectionOnly;
            if (!TryGetOperationScope("中英文之间加空格", out selectionOnly)) return;
            WordTransaction.Run(WordApp, "中英文之间加空格", delegate
            {
                WordReplace(true, "([A-Za-z])([㐀-﨩])", "\\1 \\2", selectionOnly);
                WordReplace(true, "([㐀-﨩])([A-Za-z])", "\\1 \\2", selectionOnly);
            });
        }

        private void btnFormatE2C_Click(object sender, RibbonControlEventArgs e)
        {
            bool selectionOnly;
            if (!TryGetOperationScope("标点符号(英转中)", out selectionOnly)) return;
            WordTransaction.Run(WordApp, "标点符号(英转中)", delegate
            {
                WordReplace(true, "([!0-9])\\.([!0-9])", "\\1。\\2", selectionOnly);

                string[] eArray = { ",", ";", ":", "?", "!", "-", "~", "(", ")", "[", "]" };
                string[] cArray = { "，", "；", "：", "？", "！", "—", "～", "（", "）", "［", "］" };
                for (int i = 0; i < eArray.Length; i++)
                {
                    WordReplace(false, eArray[i], cArray[i], selectionOnly);
                }

                WordReplace(true, "\"(*)\"", "“\\1”", selectionOnly);
            });
        }

        private void btnFormatC2E_Click(object sender, RibbonControlEventArgs e)
        {
            if (WordApp.Options.AutoFormatAsYouTypeReplaceQuotes)
            {
                string text = "Word自动更正选项中，已开启输入直引号自动更正为弯引号。" +
                    "\r\n此功能将影响中文引号的转换。要关闭此选项并开始转换吗？" +
                    "\r\n\r\n点击\"是\"将关闭该自动更正选项并转换。\r\n点击\"否\"将直接转换，引号可能被Word自动更正。" +
                    "\r\n点击\"取消\"退出该操作。";
                DialogResult dr = MessageBox.Show(text, "中文标点符号转为英文", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                if (dr == DialogResult.Yes) WordApp.Options.AutoFormatAsYouTypeReplaceQuotes = false;
                else if (dr == DialogResult.Cancel) return;
            }

            bool selectionOnly;
            if (!TryGetOperationScope("标点符号(中转英)", out selectionOnly)) return;
            WordTransaction.Run(WordApp, "标点符号(中转英)", delegate
            {
                string[] cArray = { "。", "，", "；", "：", "？", "！", "—", "～", "（", "）", "［", "］", "“", "”", "‘", "’" };
                string[] eArray = { ".", ",", ";", ":", "?", "!", "-", "~", "(", ")", "[", "]", "\"", "\"", "'", "'" };
                for (int i = 0; i < cArray.Length; i++)
                {
                    WordReplace(false, cArray[i], eArray[i], selectionOnly);
                }
            });
        }

        private void btnFormatFrame2txt_Click(object sender, RibbonControlEventArgs e)
        {
            Frame2txt();
        }

        private void Frame2txt()
        {
            WordTransaction.Run(WordApp, "文本框转文字", delegate
            {
                if (WordApp.Selection.ShapeRange.Count > 0)
                {
                    MSWord.Shape sh = WordApp.Selection.ShapeRange[1];
                    string t = sh.TextFrame.TextRange.Text;
                    sh.Delete();
                    WordApp.Selection.TypeText(t);
                }
            });
        }

        private void btnFormatParaPage_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                WordTransaction.Run(WordApp, "段前分页", delegate
                {
                    foreach (MSWord.Paragraph p in WordApp.Selection.Paragraphs)
                    {
                        p.Format.PageBreakBefore = p.Format.PageBreakBefore == -1 ? 0 : -1;
                    }
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "所选段落另起一页",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnClearFormat_Click(object sender, RibbonControlEventArgs e)
        {
            try { QuickToolsService.ClearFormatting(WordApp); }
            catch (Exception ex) { ShowQuickToolError("清除格式", ex); }
        }

        private void btnCleanupPageBreak_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                bool selectionOnly;
                if (!TryGetOperationScope("删除分页符", out selectionOnly)) return;
                QuickToolsService.DeletePageBreaks(WordApp, selectionOnly);
            }
            catch (Exception ex) { ShowQuickToolError("删除分页符", ex); }
        }

        private void btnCleanupSectionBreak_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                bool hasSelection = WordApp.Selection.Characters.Count > 1;
                string msg = hasSelection
                    ? "删除选区内的分节符会合并页面设置，确定继续？"
                    : "您未选定范围，将删除全文分节符并合并页面设置，确定继续？";
                DialogResult dr = MessageBox.Show(msg, "删除分节符",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (dr != DialogResult.Yes) return;

                QuickToolsService.DeleteSectionBreaks(WordApp, hasSelection);
            }
            catch (Exception ex) { ShowQuickToolError("删除分节符", ex); }
        }

        private void btnCleanupFooter_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                DialogResult dr = MessageBox.Show("确定清空文档所有节的页脚内容（含页码域）并去除页脚边框吗？", "删除页脚",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (dr != DialogResult.Yes) return;
                QuickToolsService.DeleteAllFooters(WordApp);
            }
            catch (Exception ex) { ShowQuickToolError("删除页脚", ex); }
        }

        private void btnCleanupImages_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                bool selectionOnly;
                if (!TryGetOperationScope("删除全部图片", out selectionOnly)) return;
                QuickToolsService.DeleteAllImages(WordApp, selectionOnly);
            }
            catch (Exception ex) { ShowQuickToolError("删除全部图片", ex); }
        }

        private void btnCleanupTables_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                bool selectionOnly;
                if (!TryGetOperationScope("删除全部表格", out selectionOnly)) return;
                QuickToolsService.DeleteAllTables(WordApp, selectionOnly);
            }
            catch (Exception ex) { ShowQuickToolError("删除全部表格", ex); }
        }

        private void btnCleanupCharts_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                bool selectionOnly;
                if (!TryGetOperationScope("删除全部图表", out selectionOnly)) return;
                QuickToolsService.DeleteAllCharts(WordApp, selectionOnly);
            }
            catch (Exception ex) { ShowQuickToolError("删除全部图表", ex); }
        }

        private void btnCleanupTextFrames_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                DialogResult dr = MessageBox.Show("将把文档中所有文本框内容转为普通正文并删除原文本框，是否继续？", "全文框转文字",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (dr != DialogResult.Yes) return;
                QuickToolsService.ConvertAllTextBoxesToText(WordApp);
            }
            catch (Exception ex) { ShowQuickToolError("全文框转文字", ex); }
        }

        private void btnAutoFormatPlan_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                AutoFormatService.PreviewAndFormat(WordApp, ActivePreset, ApplyFontSpec);
            }
            catch (Exception ex) { ShowQuickToolError("一键智能排版", ex); }
        }
    }
}
