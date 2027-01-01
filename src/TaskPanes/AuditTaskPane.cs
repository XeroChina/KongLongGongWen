using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Services;

namespace 公文排版.TaskPanes
{
    /// <summary>
    /// Task C4 公文国标合规体检侧边栏：列表展示问题、单击精确定位、一键修复可修项。
    /// </summary>
    public partial class AuditTaskPane : UserControl
    {
        private readonly MSWord.Application _app;
        private readonly List<AuditIssue> _issues = new List<AuditIssue>();

        public AuditTaskPane()
            : this(null)
        {
        }

        public AuditTaskPane(MSWord.Application app)
        {
            InitializeComponent();
            _app = app;
            UpdateSummary();
        }

        /// <summary>执行一次全量体检并刷新列表。</summary>
        public void RunAudit()
        {
            if (_app == null || _app.Documents.Count == 0)
            {
                _issues.Clear();
                RefreshList();
                lblSummary.Text = "请先打开一个公文文档";
                return;
            }

            _issues.Clear();
            List<AuditIssue> found = ComplianceAuditService.AuditDocument(_app);
            if (found != null) _issues.AddRange(found);
            RefreshList();
            UpdateSummary();
        }

        private void RefreshList()
        {
            lvIssues.BeginUpdate();
            try
            {
                lvIssues.Items.Clear();
                for (int i = 0; i < _issues.Count; i++)
                {
                    AuditIssue issue = _issues[i];
                    if (issue == null) continue;

                    ListViewItem item = new ListViewItem(issue.SeverityText);
                    item.SubItems.Add(issue.Title);
                    item.SubItems.Add(issue.ParagraphIndex > 0 ? "第 " + issue.ParagraphIndex + " 段" : "文档级");
                    item.SubItems.Add(issue.Snippet);
                    item.Tag = issue;
                    if (issue.Severity == AuditSeverity.Error)
                    {
                        item.ForeColor = Color.FromArgb(180, 40, 40);
                    }
                    else
                    {
                        item.ForeColor = Color.FromArgb(150, 110, 20);
                    }
                    lvIssues.Items.Add(item);
                }
            }
            finally
            {
                lvIssues.EndUpdate();
            }
            UpdateButtons();
        }

        private void UpdateSummary()
        {
            int errors = 0;
            int warnings = 0;
            for (int i = 0; i < _issues.Count; i++)
            {
                if (_issues[i] == null) continue;
                if (_issues[i].Severity == AuditSeverity.Error) errors++;
                else warnings++;
            }
            lblSummary.Text = "严重 " + errors + " 项 / 建议 " + warnings + " 项";
        }

        private void UpdateButtons()
        {
            bool hasSelection = lvIssues.SelectedItems.Count > 0;
            btnFixSelected.Enabled = hasSelection;
            btnFixAll.Enabled = _issues.Count > 0;
        }

        private AuditIssue GetSelectedIssue()
        {
            if (lvIssues.SelectedItems.Count == 0) return null;
            return lvIssues.SelectedItems[0].Tag as AuditIssue;
        }

        private void btnReAudit_Click(object sender, EventArgs e)
        {
            RunAudit();
        }

        private void lvIssues_SelectedIndexChanged(object sender, EventArgs e)
        {
            UpdateButtons();
            AuditIssue issue = GetSelectedIssue();
            if (issue != null) ComplianceAuditService.NavigateToIssue(_app, issue);
        }

        private void lvIssues_Click(object sender, EventArgs e)
        {
            AuditIssue issue = GetSelectedIssue();
            if (issue != null) ComplianceAuditService.NavigateToIssue(_app, issue);
        }

        private void btnFixSelected_Click(object sender, EventArgs e)
        {
            AuditIssue issue = GetSelectedIssue();
            if (issue == null) return;
            if (!issue.CanAutoFix)
            {
                MessageBox.Show("该问题需要人工判断，暂不支持自动修复。", "修复选中项",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                if (ComplianceAuditService.FixIssue(_app, issue))
                {
                    MessageBox.Show("已修复：" + issue.Title, "修复选中项",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    RunAudit();
                }
                else
                {
                    MessageBox.Show("未能自动修复该问题，请人工处理。", "修复选中项",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "修复选中项时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnFixAll_Click(object sender, EventArgs e)
        {
            try
            {
                int fixedCount = ComplianceAuditService.FixAllAutoFixable(_app, _issues);
                MessageBox.Show("已自动修复 " + fixedCount + " 项。", "一键修复全部可修项",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                RunAudit();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "一键修复时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnSanitize_Click(object sender, EventArgs e)
        {
            using (frmSanitizeOptions dlg = new frmSanitizeOptions(true))
            {
                if (dlg.ShowDialog(FindForm()) != DialogResult.OK) return;
                try
                {
                    SanitizeReport report = SanitizeService.ExecuteSanitize(_app, dlg.Options);
                    if (report != null && report.Succeeded)
                    {
                        MessageBox.Show(report.BuildSummary(), "清洁定稿脱敏",
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, "清洁定稿脱敏时出错",
                        MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                }
            }
        }
    }
}
