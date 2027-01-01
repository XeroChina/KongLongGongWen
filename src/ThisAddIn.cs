using System;
using MSWord = Microsoft.Office.Interop.Word;
using MSOffice = Microsoft.Office.Core;
using Microsoft.Office.Tools.Word;
using Microsoft.Office.Tools;
using System.Windows.Forms;
using System.Diagnostics;
using 公文排版.TaskPanes;

namespace 公文排版
{
    public partial class ThisAddIn
    {
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            this.Application.WindowSelectionChange += Application_WindowSelectionChange;
        }

        /// <summary>
        /// 主处理器：只负责根据文档保护状态启用/禁用功能区控件。
        /// Ribbon 自身状态（着重号、隐藏文字、选定内容按钮）由 Ribbon1.WordApp_WindowSelectionChange 负责。
        /// </summary>
        private void Application_WindowSelectionChange(MSWord.Selection Sel)
        {
            try
            {
                if (Sel == null) return;
                bool editable = Sel.Document.ProtectionType == MSWord.WdProtectionType.wdNoProtection;
                ControlEnable(editable);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Application_WindowSelectionChange: " + ex.Message);
                try { this.Application.StatusBar = ex.Message; } catch { }
            }
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            try
            {
                DisposeAuditTaskPane();
                this.Application.WindowSelectionChange -= Application_WindowSelectionChange;
                this.Application.DocumentOpen -= Application_DocumentOpen;
                this.Application.WindowActivate -= Application_WindowActivate;
                this.Application.DocumentBeforeClose -= Application_DocumentBeforeClose;
                this.Application.ProtectedViewWindowActivate -= Application_ProtectedViewWindowActivate;
                ((MSWord.ApplicationEvents4_Event)this.Application).NewDocument -= ThisAddIn_NewDocument;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Shutdown: " + ex.Message);
            }
        }

        // ============ Task C4：格式体检任务窗格 ============

        private CustomTaskPane _auditPane;
        private AuditTaskPane _auditPaneControl;

        /// <summary>显示或隐藏格式体检侧边栏；首次显示时自动执行一次体检。</summary>
        internal void ToggleAuditTaskPane()
        {
            try
            {
                if (_auditPane == null)
                {
                    _auditPaneControl = new AuditTaskPane(this.Application);
                    _auditPane = this.CustomTaskPanes.Add(_auditPaneControl, "公文国标合规体检");
                    _auditPane.Width = 340;
                }

                _auditPane.Visible = !_auditPane.Visible;
                if (_auditPane.Visible)
                {
                    _auditPaneControl.RunAudit();
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ToggleAuditTaskPane: " + ex.Message);
                MessageBox.Show(ex.Message, "格式体检侧边栏",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void DisposeAuditTaskPane()
        {
            try
            {
                if (_auditPane != null)
                {
                    this.CustomTaskPanes.Remove(_auditPane);
                    _auditPane = null;
                }
                if (_auditPaneControl != null)
                {
                    _auditPaneControl.Dispose();
                    _auditPaneControl = null;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("DisposeAuditTaskPane: " + ex.Message);
            }
        }

        #region VSTO 生成的代码

        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);

            this.Application.DocumentOpen += Application_DocumentOpen;
            ((MSWord.ApplicationEvents4_Event)this.Application).NewDocument += ThisAddIn_NewDocument;
            this.Application.WindowActivate += Application_WindowActivate;
            this.Application.DocumentBeforeClose += Application_DocumentBeforeClose;
            this.Application.ProtectedViewWindowActivate += Application_ProtectedViewWindowActivate;
        }

        private void Application_ProtectedViewWindowActivate(MSWord.ProtectedViewWindow PvWindow)
        {
            try
            {
                ControlEnable(false);
                if (Globals.Ribbons.Ribbon1 != null)
                {
                    Globals.Ribbons.Ribbon1.btnGlobalConfig.Enabled = true;
                    Globals.Ribbons.Ribbon1.mnuPreset.Enabled = true;
                    Globals.Ribbons.Ribbon1.btnTemplateRepo.Enabled = true;
                    Globals.Ribbons.Ribbon1.mnuScriptAbout.Enabled = true;
                    Globals.Ribbons.Ribbon1.glyBak.Enabled = true;
                    Globals.Ribbons.Ribbon1.btnSpeak.Enabled = true;
                }
            }
            catch (Exception ex) { Debug.WriteLine(ex.Message); }
        }

        private void Application_DocumentBeforeClose(MSWord.Document Doc, ref bool Cancel)
        {
            try
            {
                // 关闭时不必强制禁用；如果有其他文档激活，WindowActivate 会重新判断
                if (this.Application.Documents.Count <= 1)
                    ControlEnable(false);
            }
            catch (Exception ex) { Debug.WriteLine(ex.Message); }
        }

        private void Application_WindowActivate(MSWord.Document Doc, MSWord.Window Wn)
        {
            try
            {
                if (Doc == null) return;
                bool editable = Doc.ProtectionType == MSWord.WdProtectionType.wdNoProtection;
                ControlEnable(editable);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("WindowActivate: " + ex.Message);
                try { this.Application.StatusBar = "无法获取文档保护状态,请检查Office完整性."; } catch { }
            }
        }

        /// <summary>
        /// 功能区控件是否可用.
        /// </summary>
        internal void ControlEnable(bool enable = true)
        {
            Ribbon1 rb = Globals.Ribbons.Ribbon1;
            if (rb == null) return;

            // 常驻可用：配置、方案、模板仓库、脚本关于、导出副本、朗读
            rb.btnGlobalConfig.Enabled = true;
            rb.mnuPreset.Enabled = true;
            rb.btnTemplateRepo.Enabled = true;
            rb.mnuScriptAbout.Enabled = true;
            rb.glyBak.Enabled = true;
            rb.btnSpeak.Enabled = true;

            // 文档编辑类：随文档保护状态启禁用
            rb.mnuAutoFormat.Enabled = enable;
            rb.mnuPageMargin.Enabled = enable;
            rb.mnuIndent.Enabled = enable;
            rb.mnuLineSpacing.Enabled = enable;

            rb.btnNormal.Enabled = enable;
            rb.btnTitleHei.Enabled = enable;
            rb.btnSubTitle.Enabled = enable;
            rb.btnInlineHeading.Enabled = enable;
            rb.mnuTitle1.Enabled = enable;
            rb.mnuTitle2.Enabled = enable;
            rb.mnuTitle3.Enabled = enable;
            rb.mnuTitle4.Enabled = enable;
            rb.btnRenumber.Enabled = enable;
            rb.mnuStyle.Enabled = enable;

            rb.mnuRedHeader.Enabled = enable;
            rb.mnuRedLine.Enabled = enable;
            rb.mnuBanjiClosing.Enabled = enable;
            rb.glyFoot.Enabled = enable;
            rb.glySymbol.Enabled = enable;
            rb.btnAttachmentNote.Enabled = enable;
            rb.mnuSeal.Enabled = enable;

            rb.mnuTableFormat.Enabled = enable;
            rb.btnTableRepeatHeader.Enabled = enable;
            rb.btnTableFitMargin.Enabled = enable;
            rb.mnuImageTools.Enabled = enable;

            rb.btnAuditPane.Enabled = enable;
            rb.mnuCleanFinal.Enabled = enable;
            rb.mnuFontChange.Enabled = enable;
            rb.mnuCleanup.Enabled = enable;
            rb.mnuCharMarks.Enabled = enable;
            rb.btnUnderDot.Enabled = enable;
            rb.btnHideFont.Enabled = enable;

            rb.btnBatchPdf.Enabled = enable;
            rb.btnBatchMerge.Enabled = enable;
            rb.mnuBatchSplit.Enabled = enable;
            rb.btnSplitByPage.Enabled = enable;
            rb.btnSplitSelection.Enabled = enable;
            rb.btnBatchToolbox.Enabled = enable;
            rb.mnuQuickPrint.Enabled = enable;
            rb.btnProtectDoc.Enabled = enable;
            rb.glyPassword.Enabled = enable;
        }

        private void ThisAddIn_NewDocument(MSWord.Document Doc)
        {
            try { ControlEnable(true); }
            catch (Exception ex) { Debug.WriteLine(ex.Message); }
        }

        private void Application_DocumentOpen(MSWord.Document Doc)
        {
            try
            {
                if (Doc == null) return;
                bool editable = Doc.ProtectionType == MSWord.WdProtectionType.wdNoProtection;
                ControlEnable(editable);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("DocumentOpen: " + ex.Message);
            }
        }

        #endregion
    }
}